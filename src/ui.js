{
const $ = id => document.getElementById(id);
const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = CORE.fmt;
const KEY = 'unibit-stipendii-params-v1';
let P = clone(CORE.DEFAULTS);
try { const s = JSON.parse(localStorage.getItem(KEY) || 'null'); if (s) P = merge(clone(CORE.DEFAULTS), s); } catch (e) {}
let L = null, E = null, choices = {}, tab = 'sum', open = new Set(), query = '', fileName = '';
const CK = 'unibit-stipendii-corr-v2';
let corr = { ver: {}, dec: {} };
try { const c = JSON.parse(localStorage.getItem(CK) || 'null'); if (c) { corr = { ver: c.ver || {}, dec: c.dec || {} }; choices = c.choices || {}; } } catch (e) {}
function saveCorr() { try { localStorage.setItem(CK, JSON.stringify({ ver: corr.ver, dec: corr.dec, choices })); } catch (e) {} }

function clone(o) { return JSON.parse(JSON.stringify(o)); }
function merge(a, b) { for (const k in b) { if (b[k] && typeof b[k] === 'object' && !Array.isArray(b[k]) && a[k]) merge(a[k], b[k]); else a[k] = b[k]; } return a; }
function save() { try { localStorage.setItem(KEY, JSON.stringify(P)); } catch (e) {} }
function getP(path) { return path.split('.').reduce((o, k) => o[k], P); }
function setP(path, v) { const ks = path.split('.'), last = ks.pop(); ks.reduce((o, k) => o[k], P)[last] = v; }

/* ---------- параметри ---------- */
function bindParams() {
  document.querySelectorAll('[data-p]').forEach(el => {
    el.value = getP(el.dataset.p);
    el.addEventListener('input', () => {
      let v = el.value;
      if (el.type === 'number' && !el.dataset.p.startsWith('quotas.')) { v = parseFloat(v); if (!isFinite(v)) return; }
      setP(el.dataset.p, v); save(); recompute();
    });
  });
  renderDict(); mwInfo();
}
function mwInfo() {}
function renderDict() {
  $('dict').innerHTML = P.dict.map((d, i) => `<tr><td><input type="text" value="${esc(d.k)}" data-di="${i}" aria-label="Ключова дума"></td><td style="width:42%"><select data-da="${i}" aria-label="Действие">${Object.entries(CORE.ACTIONS).map(([k, t]) => `<option value="${k}"${k === d.a ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select></td><td><button type="button" class="link" data-dx="${i}" aria-label="Премахни">✕</button></td></tr>`).join('');
}
$('dict').addEventListener('input', e => {
  const t = e.target;
  if (t.dataset.di != null) P.dict[+t.dataset.di].k = t.value;
  if (t.dataset.da != null) P.dict[+t.dataset.da].a = t.value;
  save(); recompute();
});
$('dict').addEventListener('click', e => { const i = e.target.dataset.dx; if (i != null) { P.dict.splice(+i, 1); save(); renderDict(); recompute(); } });
$('addDict').onclick = () => { P.dict.push({ k: '', a: 'check' }); renderDict(); };
$('reset').onclick = () => { const q = P.quotas; P = clone(CORE.DEFAULTS); P.quotas = q; save(); bindParams(); recompute(); };

/* ---------- файл ---------- */
const drop = $('drop');
drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
drop.addEventListener('dragleave', () => drop.classList.remove('over'));
drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('over'); if (e.dataTransfer.files[0]) readFile(e.dataTransfer.files[0]); });
$('file').addEventListener('change', e => { if (e.target.files[0]) readFile(e.target.files[0]); });
function readFile(f) {
  fileName = f.name;
  $('val').innerHTML = '<div class="msg w">Прочитане на данните…</div>';
  const r = new FileReader();
  r.onload = () => {
    try {
      if (typeof XLSX === 'undefined') throw new Error('библиотеката за Excel не се зареди - проверете интернет връзката и презаредете страницата');
      const wb = XLSX.read(new Uint8Array(r.result), { type: 'array', cellDates: true });
      L = CORE.load(wb); open.clear();
      if (L.students) L.students.forEach(s => { s.ver0 = s.ver; s.note0 = s.note; });
    } catch (err) { L = { errors: ['Файлът не може да бъде прочетен: ' + err.message], warnings: [] }; }
    showValidation(); recompute();
  };
  r.readAsArrayBuffer(f);
}
function showValidation() {
  let h = '';
  if (L.errors.length) {
    h += '<div class="msg e"><b>Файлът не може да се обработи.</b> Поправете следното в Excel и го изберете отново:</div>' + L.errors.map(e => `<div class="msg e">• ${esc(e)}</div>`).join('');
  } else {
    const n = L.students.length, ver = L.students.filter(s => s.ver != null).length;
    h += `<div class="msg o"><b>Файлът е прочетен:</b> ${esc(fileName)} - ${n} заявления (лист „${esc(L.fName)}“), проверен успех при ${ver} от тях (лист „${esc(L.wName)}“).</div>`;
    if (L.warnings.length) h += `<details class="warn" open><summary>${L.warnings.length} ${L.warnings.length === 1 ? 'предупреждение: прочетете го' : 'предупреждения: прочетете ги'}, класирането е направено</summary>${L.warnings.map(w => `<div class="msg w">${esc(w)}</div>`).join('')}</details>`;
    else h += '<div class="msg o">Проверката на входа не откри проблеми: всички листове и колони са на място, всеки студент има ред в работния лист, видовете стипендии са разпознати.</div>';
  }
  $('val').innerHTML = h;
  $('dropT').textContent = L.errors.length ? 'Изберете поправения файл' : 'Зареден: ' + fileName + ': клик, за да смените';
}

/* ---------- модел на изгледите (за екрана и за Excel) ---------- */
function stLabel(blk, s, o) {
  if (blk === 'no') return ['недопуснат(а)', 'no'];
  if (blk === 'check') return ['за проверка', 'chk'];
  if (blk === 'choice') return ['с право на избор', 'ch'];
  if (o && o.appr === false) return ['резерва', 'res'];
  if (o && o.appr === true) return ['одобрен(а)', 'ok'];
  return ['класиран(а)', 'ok'];
}
function rowCls(blk, s) {
  if (blk === 'no') return 'no';
  if (blk === 'check') return 'chk';
  if (blk === 'choice') return 'ch';
  if (s.act.orange) return 'flag';
  return '';
}
const BL = { ok: 'Класирани', choice: 'С право на избор', check: 'За проверка (извън класирането)', no: 'Недопуснати' };
function placeOf(s, key) { const o = s[key]; return o && o.place ? o.place : '-'; }
function prioTxt(s, key) {
  if (!s.cats.prio) return 'не е кандидатствал(а)';
  const o = s[key]; if (!o) return '-';
  if (o.st === 'ok') return 'място ' + o.place + (o.appr === true ? ', одобрен(а)' : o.appr === false ? ', резерва' : '');
  if (o.st === 'check') return 'за проверка';
  return 'не - ' + o.why.join('; ');
}
function succTxt(s) {
  if (!s.cats.succ) return 'не е кандидатствал(а)';
  const o = s.succ; if (!o) return '-';
  if (o.st === 'ok') return 'място ' + o.place + (o.appr === true ? ', одобрен(а)' : o.appr === false ? ', резерва' : '');
  if (o.st === 'choice') return 'при избор „по успех“: място ' + o.place;
  if (o.st === 'check') return 'за проверка';
  return 'не - ' + o.why.join('; ');
}
const COLS = {
  base: [['№', 5, 'n'], ['Място', 7, 'n'], ['Име, презиме и фамилия', 30], ['Статус', 16], ['Курс', 6, 'n'], ['Специалност', 18], ['Проверен успех', 10, 'n'], ['Деклариран успех', 10, 'n']],
};
function baseCells(i, place, s, st) { return [i + 1, place, s.name, st, s.course == null ? '' : s.course, s.spec, s.g == null ? '-' : fmt(s.g, 3), s.decl == null ? '-' : fmt(s.decl)]; }

function rankedModel(id, title, intro, v, key, extraCols, extraFn, order) {
  const blocks = [];
  (order || ['ok', 'choice', 'check', 'no']).forEach(b => {
    const list = v[b] || [];
    if (b === 'choice' && !list.length) return;
    const rows = list.map((x, i) => {
      const s = x.s, o = s[key];
      const st = stLabel(b, s, b === 'ok' ? o : null);
      const place = b === 'ok' ? (o && o.place) || (x.place || '-') : b === 'choice' ? (x.place || placeOf(s, key)) : '-';
      return { s, cls: rowCls(b, s), badge: st[1], orange: b === 'ok' && s.act.orange, cells: baseCells(i, place, s, st[0]).concat(extraFn(s, x, b)), why: x.why };
    });
    let sub = '';
    if (b === 'ok' && v.quota != null) { const a = list.length; sub = `одобрени ${Math.min(a, v.quota)} от ${v.quota} бройки · резерва ${Math.max(0, a - v.quota)} · свободни бройки ${Math.max(0, v.quota - a)}`; }
    if (b === 'ok' && v.quota === null && (key === 'succ' || key === 'prio' || key === 'prioAlt')) sub = 'бройките не са въведени: всички са „класирани“, без разделение одобрени/резерва';
    blocks.push({ label: BL[b] + ' - ' + list.length, sub, rows, kind: b });
  });
  return { id, title, intro, cols: COLS.base.concat(extraCols), blocks };
}
function rightModel(id, title, intro, v, extraCols, extraFn) {
  const L2 = { ok: 'По право', choice: 'Избрали друга стипендия', check: 'За проверка (извън класирането)', no: 'Без право' };
  const blocks = ['ok', 'choice', 'check', 'no'].map(b => {
    const list = v[b]; if (!list.length && b === 'choice') return null;
    const rows = list.map((x, i) => {
      const s = x.s, lbl = b === 'ok' ? ['по право', 'ok'] : b === 'choice' ? ['избрал(а) по успех', 'ch'] : b === 'check' ? ['за проверка', 'chk'] : ['без право', 'no'];
      const fl = b === 'ok' && (s.act.orange || (id === 'for' && s.flagRight.for) || (id === 'par' && s.flagRight.par));
      return { s, orange: fl, cls: b === 'no' ? 'no' : b === 'check' ? 'chk' : b === 'choice' ? 'ch' : fl ? 'flag' : '', badge: lbl[1], cells: baseCells(i, '-', s, lbl[0]).concat(extraFn(s, x, b)), why: x.why };
    });
    return { label: L2[b] + ' - ' + list.length, rows, kind: b };
  }).filter(Boolean);
  return { id, title, intro, cols: COLS.base.concat(extraCols), blocks };
}
function gotTxt(s) { return s.got.length ? s.got.join(' + ') : 'нищо'; }

function buildModels() {
  const q = E.quotas, T = P.thr, M = [];
  const nm = new Map();
  [['По успех', E.succ], ['Приоритетни', E.prio], ['Ниски доходи', E.li], ['Значими постижения', E.ach], ['По право - чуждестранни', E.rFor], ['По право - неравностойно', E.rDis], ['По право - майки и бащи', E.rPar]].forEach(([n, v]) => v.no.forEach(x => {
    const o = nm.get(x.s.email) || { s: x.s, cats: [], why: [] }; o.cats.push(n); o.why.push(n + ': ' + x.why.join('; ')); nm.set(x.s.email, o);
  }));
  E._nod = [...nm.values()].sort((a, b) => a.s.name.localeCompare(b.s.name, 'bg'));
  M.push({ id: 'succ', short: 'По успех', count: E.succ.ok.length, model: rankedModel('succ', 'Стипендия по успех', [
    `Правила, разд. IV. Право имат студентите в редовна форма, държавна поръчка, със среден успех от предходните два семестъра не по-нисък от ${fmt(T.succ)} (използва се „Успех след проверка“ на учебния отдел). Класират се по успех в низходящ ред до изчерпване на бройките${q.succ != null ? ' (' + q.succ + ')' : ''}. Изплаща се 5 месеца.`,
    'Не участват: студентите в I курс, I семестър; в платено обучение; защитилите; чуждестранните по спогодба - те получават стипендия по право + приоритетни (ПМС 90, чл. 2, ал. 1).',
    'Съчетава се с приоритетни и значими постижения. Не се съчетава с ниски доходи (ПМС 90, чл. 4, ал. 7), нито със стипендия по право за неравностойно положение или майки/бащи (Правилата не го допускат). Тези студенти са в блок „С право на избор“, докато не се отбележи избор в раздел „Избор на стипендия“.',
    'Равен успех = равно място; при равен успех подредбата е по час на подаване на заявлението.'
  ], E.succ, 'succ', [['Заявил(а) и', 26], ['Получава общо', 28]], s => [Object.keys(s.cats).filter(k => k !== 'succ').map(k => CORE.CATNAME[k]).join(', ') || '-', gotTxt(s)]) });
  M.push({ id: 'prio', short: 'Приоритетни ≥ ' + fmt(T.prio), count: E.prio.ok.length, model: rankedModel('prio', `Приоритетни направления ≥ ${fmt(T.prio)}`, [
    `Правила, разд. VII; ПМС 64/2016. Право имат студентите в специалност от приоритетно направление (${esc(P.prioFields)}) с успех не по-нисък от ${fmt(T.prio)} и всички положени изпити. Класират се по успех до изчерпване на бройките${q.prio != null ? ' (' + q.prio + ')' : ''}. Изплаща се 5 месеца.`,
    `Прилаганият праг е ${fmt(T.prio)} (да се уточни); в текста на Правилата, разд. VII, т. 2 е записано 5.00 - вижте раздел „Приоритетни ≥ ${fmt(T.prioAlt)}“.`,
    'Съчетава се с всяка друга стипендия: по успех, значими постижения и стипендиите по право (ПМС 90, чл. 4, ал. 7; Правила, разд. VII, т. 3). Плаща се от отделни средства (35%, ПМС 90, чл. 2, ал. 1).'
  ], E.prio, 'prio', [['Получава общо', 30]], s => [gotTxt(s)]) });
  M.push({ id: 'alt', short: 'Приоритетни ≥ ' + fmt(T.prioAlt), count: E.prioAlt.ok.length, model: rankedModel('alt', `Приоритетни направления ≥ ${fmt(T.prioAlt)} (само за сравнение)`, [
    `Само за сравнение: същото класиране при праг ${fmt(T.prioAlt)}. Не е официалното класиране - то е в раздел „Приоритетни ≥ ${fmt(T.prio)}“.`,
    (d => `Разлика: ${d} ${d === 1 ? 'студент влиза' : 'студенти влизат'} при ${fmt(T.prioAlt)}, но не и при ${fmt(T.prio)}.`)(E.prioAlt.ok.length - E.prio.ok.length)
  ], E.prioAlt, 'prioAlt', [['При прилагания праг', 28]], s => [prioTxt(s, 'prio')]) });
  M.push({ id: 'for', short: 'По право: чуждестранни', count: E.rFor.ok.length, model: rightModel('for', 'По право - чуждестранни студенти', [
    'Правила, разд. VI. Право имат чуждестранните студенти, приети по междуправителствени спогодби или актове на Министерския съвет, граждани на Албания, Косово, Молдова, Северна Македония, Украйна и Сърбия. В I курс - без оглед на успеха; от II курс нагоре - успех не по-нисък от ' + fmt(T.foreign) + '. Изплаща се 12 месеца, без класиране.',
    'Получават и стипендия за приоритетни направления, ако са допуснати (Правила, разд. VII, т. 3). Не участват в класирането по успех.',
    'Гражданството не е във формуляра - колоната показва предположение по идентификатора (ЕМБГ/ЛНЧ/ЕГН), без самия номер. Да се потвърди по документите. Чуждестранен с ЕГН може да е приет като постоянно пребиваващ (т. 5) - тогава се третира като български студент.'
  ], E.rFor, [['Гражданство (предположение)', 26], [`Приоритетни ${fmt(T.prio)}`, 22], [`Приоритетни ${fmt(T.prioAlt)} (сравн.)`, 22], ['Получава общо', 26]], s => [s.pidHint, prioTxt(s, 'prio'), prioTxt(s, 'prioAlt'), gotTxt(s)]) });
  M.push({ id: 'dis', short: 'По право: неравностойно', count: E.rDis.ok.length, model: rightModel('dis', 'По право - студенти в неравностойно положение', [
    'Правила, разд. I. Право имат: А) несемейни до 26 г. с двама починали родители; Б) несемейни до 26 г. с един починал родител и другия с трайни увреждания; В) студенти с трайни увреждания (50% и над); Г) несемейни до 26 г. с двама родители с трайни увреждания; Д) с мярка за закрила при навършване на пълнолетие. Изплаща се 12 месеца, вкл. в I курс, без праг на успех и без класиране.',
    'Основанието е декларирано от студента - документите (смъртни актове, ТЕЛК) не се проверяват от приложението.',
    'Съчетава се с приоритетни. По право и по успех не се съчетават - студентът избира една (раздел „Избор на стипендия“); по подразбиране - по право, защото се плаща 12 месеца, а по успех - 5.'
  ], E.rDis, [['Основание (декларирано)', 30], ['По успех', 24], ['Приоритетни', 22], ['Получава общо', 24]], s => [s.basis || '-', succTxt(s), prioTxt(s, 'prio'), gotTxt(s)]) });
  M.push({ id: 'par', short: 'По право: майки и бащи', count: E.rPar.ok.length, model: rightModel('par', 'По право - студенти майки и бащи с деца до 6 г.', [
    'Правила, разд. II; ПМС 90, чл. 3. Право имат студентките майки с дете до 6 г. и студентите бащи, когато майката не е студентка, е починала или родителските права са на бащата. Изплаща се 12 месеца, вкл. в I курс, без праг на успех и без класиране.',
    `Детето трябва да е под 6 г. към началото на семестъра (${CORE.dstr(new Date(P.semStart))}). Ако навършва 6 г. през семестъра, правото е само до края му (ПМС 90, чл. 3, ал. 5) - тогава стипендията по успех може да е по-изгодна.`,
    'Съчетава се с приоритетни. По право и по успех не се съчетават - студентът избира една (раздел „Избор на стипендия“).'
  ], E.rPar, [['Дете (декларирано)', 34], ['По успех', 24], ['Приоритетни', 22], ['Получава общо', 24]], s => [s.right.par ? s.right.par.child.replace('Дете: ', '') : '-', succTxt(s), prioTxt(s, 'prio'), gotTxt(s)]) });
  const liModel = rankedModel('li', 'Социална стипендия - ниски доходи', [
    `Правила, разд. III. Право имат студентите с брутен месечен доход на член от семейството за предходните 6 месеца не по-висок от МРЗ ${fmt(P.mwEur)} € и успех не по-нисък от ${fmt(T.li)}. Изплаща се 5 месеца.`,
    'Правилата не определят критерий за подреждане - подредени са по доход, от най-ниския.',
    'Не се съчетава със стипендия по успех (ПМС 90, чл. 4, ал. 7). Ако студентът е класиран и по успех, е в блок „С право на избор“ - изборът се отбелязва в раздел „Избор на стипендия“ (по подразбиране: по успех).'
  ], E.li, 'liX', [['Доход на член (евро)', 12, 'n'], ['По успех', 26], ['Получава общо', 24]], s => [s.income == null ? '-' : fmt(s.income), succTxt(s), gotTxt(s)]);
  liModel.blocks.forEach(b => { if (b.kind === 'ok') b.rows.forEach(r => { r.cells[1] = r.s.liPlace; if (r.s.liAppr === true) { r.cells[3] = 'одобрен(а)'; } else if (r.s.liAppr === false) { r.cells[3] = 'резерва'; r.badge = 'res'; } else r.cells[3] = 'допуснат(а)'; }); });
  M.push({ id: 'li', short: 'Ниски доходи', count: E.li.ok.length, model: liModel });
  const achModel = rankedModel('ach', 'Значими постижения в научноизследователска, спортна и художествено-творческа дейност', [
    `Правила, разд. V; ПМС 90, чл. 8а. Право да кандидатстват имат студентите с успех не по-нисък от ${fmt(T.ach)}. Постижението трябва да е от изминалия семестър (или в процес на разработка) и да не е задължение по учебния план (курсова, дипломна работа). Изплаща се 5 месеца; до 5% от средствата.`,
    'Приложението проверява само успеха. Самото постижение (документи и презентация) се оценява от комисията.',
    'Съчетава се със стипендиите по успех и за приоритетни направления.'
  ], E.ach, 'achX', [['По успех', 24], ['Приоритетни', 22], ['Получава общо', 30]], s => [succTxt(s), prioTxt(s, 'prio'), gotTxt(s)]);
  achModel.blocks.forEach(b => { if (b.kind === 'ok') b.rows.forEach(r => { r.cells[1] = r.s.achPlace; r.cells[3] = r.s.achAppr === false ? 'резерва' : 'допуснат(а)'; }); });
  M.push({ id: 'ach', short: 'Значими постижения', count: E.ach.ok.length, model: achModel });
  M.push({ id: 'cho', short: 'Избор на стипендия', count: E.choices.filter(c => !choices[c.s.email]).length, warn: true, model: choiceModel() });
  M.push({ id: 'rev', short: 'За проверка', count: E.review.length, warn: true, model: reviewModel() });
  M.push({ id: 'nod', short: 'Недопуснати', count: E._nod.length, model: nodModel() });
  M.push({ id: 'all', short: 'Всички студенти', count: E.students.length, model: allModel() });
  return M;
}
function choiceModel() {
  const rows = E.choices.map((c, i) => {
    const s = c.s, pend = !choices[s.email], lbl = c.options.find(o => o[0] === c.cur)[1];
    return { s, choice: c, pend, cls: 'ch', badge: 'ch', cells: [i + 1, '-', s.name, pend ? 'чака потвърждение' : 'избрано: ' + lbl, s.course, s.spec, s.g == null ? '-' : fmt(s.g, 3), s.decl == null ? '-' : fmt(s.decl), s.phone || '-', c.options.map(o => o[1]).join(' или '), lbl, c.warn || '-'], why: c.why.concat(pend ? ['Изборът не е потвърден - временно се прилага подразбиращото се: ' + lbl] : []) };
  });
  rows.sort((a, b) => (b.pend - a.pend) || a.s.name.localeCompare(b.s.name, 'bg')); rows.forEach((r, i) => r.cells[0] = i + 1);
  const np = rows.filter(r => r.pend).length;
  return { id: 'cho', title: 'Избор на стипендия', intro: [
    'Съдържа студентите, които отговарят на условията за две стипендии, които не могат да се получават едновременно. Студентът трябва да заяви коя избира. Отбележете избора му в колоната „Избрана стипендия“ и класирането във всички раздели се преизчислява веднага.',
    'Докато изборът не е потвърден, временно се прилага подразбиращото се (по успех - при успех или ниски доходи; по право - при по право или по успех), а студентът е в блок „Чакат потвърждение“.',
    'По успех или ниски доходи: ПМС 90, чл. 4, ал. 7 - „по свой избор само една от тях“.',
    'По право (неравностойно положение, майки/бащи) или по успех: Правилата разрешават по право + приоритетни, но не и по право + по успех. Изключение: ако детето навършва 6 г. през семестъра, правото по право е само до края му - вижте предупреждението.',
    'Комбинации без избор (получават и двете): по успех + приоритетни; по право + приоритетни; значими постижения + по успех / приоритетни.'
  ], cols: COLS.base.concat([['Телефон', 14], ['Между', 24], ['Избрана стипендия', 22], ['Внимание', 30]]),
  blocks: [{ label: 'Чакат потвърждение - ' + np, rows: rows.filter(r => r.pend), kind: 'choice' }, { label: 'Потвърден избор - ' + (rows.length - np), rows: rows.filter(r => !r.pend), kind: 'choice' }] };
}
function reviewModel() {
  const rows = E.review.slice().sort((a, b) => a.s.name.localeCompare(b.s.name, 'bg')).map((x, i) => {
    const s = x.s;
    return { s, cls: 'chk', badge: 'chk', cells: [i + 1, '-', s.name, 'за проверка', s.course, s.spec, s.g == null ? '-' : fmt(s.g, 3), s.decl == null ? '-' : fmt(s.decl), s.phone || '-', gotTxt(s)], why: x.why };
  });
  return { id: 'rev', title: 'За проверка (извън класирането)', intro: [
    'Студентите, които не са класирани в някоя категория, защото липсват данни: няма проверен успех, липсва оценка или документ (по бележка на учебния отдел), не е посочено основание или дата на раждане на детето.',
    'След като учебният отдел допълни данните, заредете файла отново - ако всичко е наред, студентът влиза автоматично в класирането на мястото, което му се полага.',
    'Класираните с бележка (жълто) не са тук - те са в класирането на съответния раздел и имат място.'
  ], cols: COLS.base.concat([['Телефон', 14], ['Получава сега', 28]]), blocks: [{ label: 'За проверка - ' + rows.length, rows, kind: 'check' }] };
}
function nodModel() {
  const rows = E._nod.map((x, i) => ({ s: x.s, cls: 'no', badge: 'no', cells: [i + 1, '-', x.s.name, 'недопуснат(а)', x.s.course, x.s.spec, x.s.g == null ? '-' : fmt(x.s.g, 3), x.s.decl == null ? '-' : fmt(x.s.decl), x.cats.join(', '), gotTxt(x.s)], why: x.why }));
  return { id: 'nod', title: 'Недопуснати - всички на едно място', intro: [
    'Всеки студент, който не отговаря на условията поне за една от стипендиите, за които е кандидатствал, с причините по категории. Един студент е тук веднъж, дори да е недопуснат в няколко категории.',
    'Колоната „Получава сега“ показва дали студентът все пак получава друга стипендия. Сравнението при праг ' + fmt(P.thr.prioAlt) + ' не се отчита.'
  ], cols: COLS.base.concat([['Недопуснат(а) за', 30], ['Получава сега', 28]]), blocks: [{ label: 'Недопуснати - ' + rows.length, rows, kind: 'no' }] };
}
function allModel() {
  const rows = E.students.slice().sort((a, b) => a.name.localeCompare(b.name, 'bg')).map((s, i) => {
    const why = [];
    if (s.cats.succ) why.push('По успех: ' + succTxt(s));
    if (s.cats.prio) why.push('Приоритетни: ' + prioTxt(s, 'prio'));
    ['for', 'dis', 'par'].forEach(k => { const o = s.right[k]; if (o) why.push('По право (' + CORE.CATNAME[k] + '): ' + (o.st === 'ok' ? 'да' : o.st === 'check' ? 'за проверка' : 'не') + ' - ' + o.why[0]); });
    if (s.cats.li) why.push('Ниски доходи: ' + (s.liFinal === 'ok' ? 'допуснат(а)' : s.liFinal === 'choice' ? 'избрано: по успех' : s.li.st === 'check' ? 'за проверка' : 'не - ' + s.li.why.join('; ')));
    if (s.cats.ach) why.push('Значими постижения: ' + (s.ach.st === 'ok' ? 'допуснат(а)' : s.ach.st === 'check' ? 'за проверка' : 'не'));
    const cls = !s.got.length ? 'no' : s.act.orange ? 'flag' : '';
    return { s, cls, badge: s.got.length ? 'ok' : 'no', cells: [i + 1, '-', s.name, s.got.length ? 'получава' : 'не получава', s.course, s.spec, s.g == null ? '-' : fmt(s.g, 3), s.decl == null ? '-' : fmt(s.decl), Object.keys(s.cats).map(k => CORE.CATNAME[k]).join(', '), gotTxt(s)], why };
  });
  return { id: 'all', title: 'Всички студенти - кой какво получава', intro: [
    'Всяко заявление с видовете стипендии, за които е кандидатствал студентът, и какво получава след прилагане на правилата, бройките и изборите. Резервите не се броят като получени.'
  ], cols: COLS.base.concat([['Кандидатствал(а) за', 34], ['Получава', 34]]), blocks: [{ label: 'Всички заявления - ' + rows.length, rows, kind: 'all' }] };
}

/* ---------- рендериране ---------- */
let MODELS = [];
function recompute() {
  mwInfo();
  if (L && !L.errors.length) { applyCorr(); E = CORE.evaluate(L.students, P, choices); MODELS = buildModels(); } else { E = null; MODELS = []; }
  corrPanel();
  steps(); renderTabs(); renderView();
  $('exp').disabled = !E;
}
function steps() {
  const s1 = !!E, s2 = s1 && E.quotas.succ != null && E.quotas.prio != null;
  const st = { 1: s1 ? 'done' : 'cur', 2: s2 ? 'done' : s1 ? 'cur' : '', 3: s2 ? 'cur' : '', 4: '' };
  document.querySelectorAll('.step').forEach(el => { el.className = 'step ' + (st[el.dataset.s] || ''); });
}
function renderTabs() {
  const t = [['sum', 'Обобщение', null]].concat(MODELS.map(m => [m.id, m.short, m.count, m.warn])).concat([['how', 'Как работи', null]]);
  if (!t.some(x => x[0] === tab)) tab = 'sum';
  $('tabs').innerHTML = t.map(([id, name, c, w]) => `<button type="button" class="tab${w && c ? ' warn' : ''}" role="tab" aria-selected="${id === tab}" data-tab="${id}">${esc(name)}${c != null ? `<span class="c">${c}</span>` : ''}</button>`).join('');
}
$('tabs').addEventListener('click', e => { const b = e.target.closest('[data-tab]'); if (b) { tab = b.dataset.tab; renderTabs(); renderView(); } });
$('q').addEventListener('input', e => { query = e.target.value.trim().toLowerCase(); renderView(); });

function renderView() {
  const v = $('view');
  if (tab === 'how') { v.innerHTML = HOW(); return; }
  if (!E) { v.innerHTML = tab === 'sum' ? `<div class="empty">Изберете файл в стъпка 1, за да видите класирането. Междувременно в раздел „Как работи“ са обяснени правилата.</div>` : ''; return; }
  if (tab === 'sum') { v.innerHTML = SUM(); return; }
  const m = MODELS.find(x => x.id === tab).model;
  v.innerHTML = `<div class="info">${m.intro.map(p => `<p style="margin:0 0 6px">${esc(p)}</p>`).join('')}</div>` + m.blocks.map(b => blockHtml(m, b)).join('');
}
function match(r) { return !query || r.s.name.toLowerCase().includes(query) || String(r.s.fn).toLowerCase().includes(query); }
function blockHtml(m, b) {
  const rows = b.rows.filter(match);
  let h = `<div class="blk">${esc(b.label)}${b.sub ? `<small>${esc(b.sub)}</small>` : ''}</div>`;
  if (!rows.length) return h + `<div class="empty">${query ? 'Няма съвпадения с търсенето.' : 'Няма студенти в този блок.'}</div>`;
  const ctls = rows.map(r => ['cho', 'all', 'nod', 'alt'].includes(m.id) ? null : ctlFor(r.s, m.id, b.kind));
  const hasCtl = ctls.some(Boolean);
  h += `<div class="scroll"><table class="t"><thead><tr>${m.cols.map(c => `<th>${esc(c[0])}</th>`).join('')}${hasCtl ? '<th>Бележка / причина</th><th>Корекция</th>' : ''}<th></th></tr></thead><tbody>`;
  rows.forEach((r, ri) => {
    const key = m.id + ':' + r.s.row + ':' + b.kind;
    h += `<tr class="${r.cls}">` + r.cells.map((c, i) => {
      if (i === 3) return `<td><span class="b ${r.badge}">${esc(c)}</span>${r.orange ? ' <span class="b flag">с бележка</span>' : ''}</td>`;
      if (m.id === 'cho' && i === 10) return `<td><select data-choose="${esc(r.s.email)}" aria-label="Избрана стипендия за ${esc(r.s.name)}"><option value=""${r.pend ? ' selected' : ''}>- чака потвърждение -</option>${r.choice.options.map(o => `<option value="${o[0]}"${!r.pend && o[0] === r.choice.cur ? ' selected' : ''}>${esc(o[1])}</option>`).join('')}</select></td>`;
      return `<td class="${m.cols[i] && m.cols[i][2] === 'n' ? 'n' : ''}">${esc(c)}</td>`;
    }).join('') + (hasCtl ? `<td style="min-width:220px;max-width:360px">${ctls[ri] ? esc(reasonFor(r.s, ctls[ri], r, m.id)) : ''}</td><td style="min-width:200px">${ctls[ri] ? ctlHtml(r.s, ctls[ri]) : ''}</td>` : '') + `<td><button type="button" class="link" data-why="${esc(key)}" aria-expanded="${open.has(key)}">${open.has(key) ? 'Скрий' : 'Защо?'}</button></td></tr>`;
    if (open.has(key)) h += `<tr class="why"><td colspan="${m.cols.length + 1 + (hasCtl ? 2 : 0)}"><ol>${r.why.map(w => `<li>${esc(w)}</li>`).join('')}</ol>${r.s.note ? `<p><b>Бележка на учебния отдел:</b> ${esc(r.s.note)}</p>` : ''}${r.s.corrTxt ? `<p><b>Корекция:</b> ${esc(r.s.corrTxt)}</p>` : ''}${!r.s.final ? '<p><b>Неокончателно заявление</b> - студентът е отбелязал, че ще прави промени.</p>' : ''}<p>Ред във формуляра: ${r.s.row} · Фак. №: ${esc(r.s.fn)} · ОКС: ${esc(r.s.oks)}</p></td></tr>`;
  });
  return h + '</tbody></table></div>';
}
$('view').addEventListener('click', e => {
  const b = e.target.closest('[data-why]'); if (!b) return;
  const k = b.dataset.why; open.has(k) ? open.delete(k) : open.add(k); renderView();
});
$('view').addEventListener('change', e => {
  const s = e.target.closest('[data-choose]'); if (!s) return;
  if (s.value) choices[s.dataset.choose] = s.value; else delete choices[s.dataset.choose]; saveCorr(); recompute();
});

function SUM() {
  const q = E.quotas, nGot = E.students.filter(s => s.got.length).length;
  const k = (t, v, sub, a) => `<div class="kpi${a ? ' alert' : ''}"><small>${esc(t)}</small><strong>${esc(v)}</strong><em>${esc(sub)}</em></div>`;
  const sOk = E.succ.ok.length, pOk = E.prio.ok.length;
  const r = (name, v, quota, extra) => { const a = v.ok.length; return `<tr><td>${esc(name)}</td><td class="n">${quota == null ? '-' : quota}</td><td class="n">${a + v.choice.length + v.check.length + v.no.length}</td><td class="n">${quota == null ? a : Math.min(a, quota)}</td><td class="n">${quota == null ? '-' : Math.max(0, a - quota)}</td><td class="n">${quota == null ? '-' : Math.max(0, quota - a)}</td><td class="n">${v.choice.length}</td><td class="n">${v.check.length}</td><td class="n">${v.no.length}</td><td>${esc(extra || '')}</td></tr>`; };
  const views = [E.succ, E.prio, E.rFor, E.rDis, E.rPar, E.li, E.ach];
  const uniq = b => { const st = new Set(); views.forEach(v => v[b].forEach(x => st.add(x.s.row))); return st.size; };
  const missingQ = q.succ == null || q.prio == null;
  const head = '<thead><tr><th>Стипендия</th><th>Бройки</th><th>Кандидати</th><th>Одобрени / с право</th><th>Резерва</th><th>Свободни</th><th>Избор</th><th>За проверка</th><th>Недопуснати</th><th>Бележка</th></tr></thead>';
  return (missingQ ? `<div class="msg w"><b>Въведете бройките</b> по успех и за приоритетни в стъпка 2 - без тях класираните не се делят на одобрени и резерва.</div>` : '') +
  `<div class="kpis">${k('Заявления', E.students.length, 'от формуляра')}${k('Получават поне една', nGot, 'след правилата и изборите')}${k('По успех', q.succ == null ? sOk : Math.min(sOk, q.succ) + ' / ' + q.succ, q.succ == null ? 'класирани' : 'одобрени / бройки', q.succ == null)}${k('Приоритетни', q.prio == null ? pOk : Math.min(pOk, q.prio) + ' / ' + q.prio, q.prio == null ? 'класирани' : 'одобрени / бройки', q.prio == null)}${k('По право', E.rFor.ok.length + E.rDis.ok.length + E.rPar.ok.length, 'без класиране')}${(n => k('Избор на стипендия', n, 'чакат потвърждение (от ' + E.choices.length + ')', n > 0))(E.choices.filter(c => !choices[c.s.email]).length)}${k('За проверка', E.review.length, 'извън класирането', E.review.length > 0)}${k('Недопуснати', uniq('no'), 'различни студенти')}</div>` +
  `<div class="info">Колоните: <b>Кандидати</b> - заявили тази стипендия; <b>Одобрени / с право</b> - получават; <b>Резерва</b> - класирани над бройките; <b>Свободни</b> - неизползвани бройки; <b>Избор</b> - имат право, но трябва да изберат между две несъвместими стипендии; <b>За проверка</b> - извън класирането, докато не се уточнят данните; <b>Недопуснати</b> - не отговарят на условията (причината е в „Защо?“). Един студент може да е в няколко категории - затова последният ред брои различните студенти.</div>` +
  `<div class="scroll"><table class="t">${head}<tbody>` +
  r('По успех', E.succ, q.succ, '') + r('Приоритетни ≥ ' + fmt(P.thr.prio), E.prio, q.prio, 'съвместима с всички') +
  r('По право - чуждестранни', E.rFor, null, E.rFor.ok.filter(x => x.s.prio && x.s.prio.st === 'ok').length + ' + приоритетни') +
  r('По право - неравностойно', E.rDis, null, E.rDis.ok.filter(x => x.s.prio && x.s.prio.st === 'ok').length + ' + приоритетни') +
  r('По право - майки и бащи', E.rPar, null, E.rPar.ok.filter(x => x.s.prio && x.s.prio.st === 'ok').length + ' + приоритетни') +
  r('Ниски доходи', E.li, q.li, '') + r('Значими постижения', E.ach, q.ach, '') +
  `<tr><td><b>Общо (различни студенти)</b></td><td></td><td class="n"><b>${E.students.length}</b></td><td class="n"><b>${nGot}</b></td><td></td><td></td><td class="n"><b>${E.choices.length}</b></td><td class="n"><b>${E.review.length}</b></td><td class="n"><b>${uniq('no')}</b></td><td>получават поне една стипендия</td></tr>` +
  '</tbody></table></div>' +
  `<div class="blk">Само за сравнение (не влиза в общия ред)</div><div class="scroll"><table class="t">${head}<tbody>` + r('Приоритетни ≥ ' + fmt(P.thr.prioAlt), E.prioAlt, q.prio, 'по текста на Правилата') + '</tbody></table></div>';
}
function HOW() {
  return `<div class="doc">
<div class="info">Тази страница обяснява на обикновен език какво прави приложението и по какви правила. Основание: <b>Правила за кандидатстване и класиране за стипендии, зимен семестър 2026/2027</b> (УниБИТ) и <b>ПМС № 90/2000</b> с последващите изменения. Където Правилата мълчат, се прилага ПМС 90.</div>
<h3>Как се работи</h3>
<ol><li>Учебният отдел проверява заявленията и попълва в „Работен лист“ <b>Успех след проверка</b> и коментари.</li><li>Отговорникът по стипендии зарежда файла тук (стъпка 1) и въвежда <b>бройките</b> (стъпка 2).</li><li>Преглежда разделите. Задължително: <b>Избор на стипендия</b> (да се потвърди със студентите) и <b>За проверка</b> (да се изясни с учебния отдел).</li><li>Нанася корекциите направо в разделите след уточняване с учебния отдел: в колона „Корекция“ въвежда проверен успех и избира за бележката „остава“, „потвърждавам бележката (отпада)“ или „отхвърлям бележката (допуснат(а))“; в „Избор на стипендия“ отбелязва избора на студента. Класирането се актуализира веднага.</li><li>Сваля Excel файла с класирането за протокола на комисията; в него има и лист „Корекции“.</li></ol><p>Корекциите и изборите се пазят в този браузър (само имейл и корекция), докато не бъдат изчистени с „Изчисти всички корекции“. На друг компютър не се виждат - записът за протокола е Excel файлът.</p>
<h3>Видовете стипендии</h3>
<div class="scroll"><table class="t"><thead><tr><th>Стипендия</th><th>Кой има право</th><th>Успех</th><th>Класиране</th><th>Месеци</th><th>Основание</th></tr></thead><tbody>
<tr><td>По право - неравностойно положение</td><td>сираци и полусираци до 26 г., с трайни увреждания (50%+), с родители с увреждания, с мярка за закрила</td><td>без праг</td><td>без - всеки с право получава</td><td class="n">12</td><td>Правила, разд. I</td></tr>
<tr><td>По право - майки и бащи</td><td>майки (бащи) с дете до 6 г.</td><td>без праг</td><td>без</td><td class="n">12*</td><td>Правила, разд. II; ПМС 90, чл. 3</td></tr>
<tr><td>По право - чуждестранни</td><td>по спогодба/акт на МС; Албания, Косово, Молдова, Сев. Македония, Украйна, Сърбия</td><td>I курс без праг; II+ ≥ ${fmt(P.thr.foreign)}</td><td>без</td><td class="n">12</td><td>Правила, разд. VI</td></tr>
<tr><td>По успех</td><td>редовно, държавна поръчка</td><td>≥ ${fmt(P.thr.succ)}</td><td>по успех до бройките</td><td class="n">5</td><td>Правила, разд. IV</td></tr>
<tr><td>Приоритетни направления</td><td>специалност в ${esc(P.prioFields)}; всички изпити положени</td><td>≥ ${fmt(P.thr.prio)} (в текста 5.00)</td><td>по успех до бройките</td><td class="n">5</td><td>Правила, разд. VII; ПМС 64/2016</td></tr>
<tr><td>Ниски доходи</td><td>доход на член ≤ МРЗ ${fmt(P.mwEur)} €</td><td>≥ ${fmt(P.thr.li)}</td><td>не е определено - по доход</td><td class="n">5</td><td>Правила, разд. III</td></tr>
<tr><td>Значими постижения</td><td>постижение от изминалия семестър, извън учебния план</td><td>≥ ${fmt(P.thr.ach)}</td><td>оценка от комисията</td><td class="n">5</td><td>Правила, разд. V; ПМС 90, чл. 8а</td></tr>
</tbody></table></div>
<p>* Ако детето навършва 6 г. през семестъра - само до края на този семестър (ПМС 90, чл. 3, ал. 5).</p>
<p><b>Никой не получава стипендия</b> в I семестър на I курс (с изключение на стипендиите по право), в платено обучение, при прекъсване/повтаряне (с изключенията в Правилата) или с неположени изпити.</p>
<h3>Кое с кое се съчетава</h3>
<p>Таблицата показва какво става, когато студентът отговаря на условията за две стипендии и е класиран в рамките на бройките и за двете.</p>
<div class="scroll"><table class="t"><thead><tr><th>Комбинация</th><th>Може ли едновременно</th><th>Основание</th></tr></thead><tbody>
<tr><td>По успех + приоритетни</td><td>да, и двете</td><td>ПМС 90, чл. 4, ал. 7</td></tr>
<tr><td>По право + приоритетни</td><td>да, и двете</td><td>Правила, разд. VII, т. 3</td></tr>
<tr><td>Значими постижения + по успех / приоритетни</td><td>да, всички</td><td>уточнено с учебния отдел</td></tr>
<tr><td>По успех + ниски доходи</td><td>не, една по избор (по подразбиране: по успех)</td><td>ПМС 90, чл. 4, ал. 7</td></tr>
<tr><td>По право (неравностойно, майки/бащи) + по успех</td><td>не, една по избор (по подразбиране: по право)</td><td>Правилата допускат само по право + приоритетни</td></tr>
<tr><td>Чуждестранни по спогодба</td><td>по право + приоритетни; по успех не участват, дори да са кандидатствали</td><td>ПМС 90, чл. 2, ал. 1</td></tr>
</tbody></table></div>
<h3>Как се определя мястото</h3>
<p>Класира се по „Успех след проверка“ от „Работен лист“, не по декларирания успех. Място = 1 + броят студенти с по-висок успех; равен успех дава равно място. Първите до бройката са „одобрени“, следващите - „резерва“. Студент без проверен успех не се класира, а отива в „За проверка (извън класирането)“.</p>
<h3>Цветовете</h3>
<ul><li><span class="b no">червено</span> - недопуснат(а) / без право; причината е в „Защо?“.</li><li><span class="b chk">оранжево</span> - за проверка (извън класирането): липсват данни; след уточняване влиза в класирането.</li><li><span class="b flag">жълто</span> - класиран(а) с бележка: има място в класирането, но нещо трябва да се потвърди (бележка на учебния отдел, гражданство, дете навършва 6 г.).</li><li><span class="b ch">синьо</span> - с право на избор между две несъвместими стипендии.</li></ul><p>Одобрените и резервите са без цвят.</p>
<p>Неокончателните заявления не се оцветяват и се класират нормално; в „Защо?“ е отбелязано, че заявлението е неокончателно.</p>
<h3>Какво приложението НЕ проверява</h3>
<ul><li>приложените документи: студентски книжки, ТЕЛК, смъртни актове, актове за раждане, документи за доходи, банкови удостоверения;</li><li>гражданството и основанието за прием на чуждестранните (показва само предположение по идентификатора);</li><li>възрастта до 26 г. при основания А, Б и Г;</li><li>самите постижения;</li><li>дали преместените студенти повтарят година поради преместването.</li></ul>
<h3>Речник</h3>
<ul><li><b>ОКС</b> - образователно-квалификационна степен (бакалавър, магистър).</li><li><b>Приоритетни направления</b> - професионални направления по ПМС 64/2016; в УниБИТ: 2.2 и 4.6.</li><li><b>т. 4 / т. 5</b> (ПМС 90, чл. 1, ал. 1) - т. 4: чужденци, приети по спогодби или актове на МС; т. 5: чужденци, постоянно пребиваващи в България - третират се като българските студенти.</li><li><b>МРЗ</b> - минималната работна заплата; таван за ниските доходи.</li><li><b>ТЕЛК</b> - решение за степен на трайно намалена работоспособност.</li><li><b>Успех след проверка</b> - средният успех, изчислен от учебния отдел по оценките в книжката.</li></ul>
<h3>Източници</h3>
<ul><li><a href="https://drive.google.com/file/d/1o5in8c8_hVbKyVI3EKqKQvLZinlGFYMc/view">Правила за кандидатстване и класиране, зимен семестър 2026/2027 (УниБИТ)</a></li><li><a href="https://www.mon.bg/nfs/2023/11/pms90-2000-stipendii-student_izm_10112023.pdf">ПМС № 90/2000 (МОН)</a></li></ul>
</div>`;
}


/* ---------- корекции ---------- */
const DECS = {
  note: [['', 'остава'], ['confirm', 'потвърждавам бележката (отпада)'], ['reject', 'отхвърлям бележката (допуснат(а))']],
  egn: [['', 'остава за уточнение'], ['confirm', 'приет(а) по спогодба (остава)'], ['reject', 'постоянно пребиваващ(а) (отпада от по право)']],
  child: [['', 'остава'], ['confirm', 'потвърждавам (право до края на семестъра)'], ['reject', 'отпада от по право']]
};
const DECT = {
  note: { confirm: 'бележката е потвърдена - отпада', reject: 'бележката е отхвърлена - допуснат(а)' },
  egn: { confirm: 'приет(а) по спогодба - остава по право', reject: 'постоянно пребиваващ(а) - отпада от по право' },
  child: { confirm: 'правото по право е потвърдено до края на семестъра', reject: 'отпада от по право' }
};
const DECW = { note: 'бележката на учебния отдел', egn: 'основанието за прием (чуждестранен с ЕГН)', child: 'правото по право (детето навършва 6 г.)' };
function applyCorr() {
  L.students.forEach(s => {
    const k = s.email, t = [];
    s.ver = corr.ver[k] != null ? corr.ver[k] : s.ver0;
    s.note = s.note0;
    s.dec = { note: corr.dec['note:' + k], egn: corr.dec['egn:' + k], child: corr.dec['child:' + k] };
    if (corr.ver[k] != null) t.push('проверен успех ' + (s.ver0 == null ? 'няма' : fmt(s.ver0, 3)) + ' → ' + fmt(corr.ver[k], 3) + (s.ver0 != null && Math.abs(s.ver0 - corr.ver[k]) > 0.0005 ? ' (във файла е ' + fmt(s.ver0, 3) + ')' : ''));
    ['note', 'egn', 'child'].forEach(x => { if (s.dec[x]) t.push(DECT[x][s.dec[x]]); });
    s.corrTxt = t.join('; ');
  });
}
function corrList() {
  if (!E) return [];
  const out = E.students.filter(s => s.corrTxt).map(s => ({ s, txt: s.corrTxt }));
  E.choices.filter(c => choices[c.s.email]).forEach(c => out.push({ s: c.s, txt: 'избрана стипендия: ' + c.options.find(o => o[0] === c.cur)[1], choice: true }));
  return out;
}
function corrPanel() {
  const l = corrList(), b = $('corrBtn');
  b.disabled = !E; b.textContent = 'Нанесени корекции (' + l.length + ')';
  $('corrClear').classList.toggle('hide', !l.length);
  const p = $('corrList');
  if (p.classList.contains('hide')) return;
  p.innerHTML = l.length ? '<div class="scroll"><table class="t"><thead><tr><th>Студент</th><th>Корекция</th><th></th></tr></thead><tbody>' + l.map(x => `<tr><td>${esc(x.s.name)}</td><td>${esc(x.txt)}</td><td><button type="button" class="link" data-undo="${esc(x.s.email)}" data-uc="${x.choice ? 1 : 0}">отмени</button></td></tr>`).join('') + '</tbody></table></div>' : '<div class="empty">Няма нанесени корекции.</div>';
}
$('corrBtn').addEventListener('click', () => { $('corrList').classList.toggle('hide'); corrPanel(); });
$('corrList').addEventListener('click', e => {
  const b = e.target.closest('[data-undo]'); if (!b) return;
  const k = b.dataset.undo;
  if (b.dataset.uc === '1') delete choices[k];
  else { delete corr.ver[k]; ['note', 'egn', 'child'].forEach(x => delete corr.dec[x + ':' + k]); }
  saveCorr(); recompute();
});
$('corrClear').addEventListener('click', () => { corr = { ver: {}, dec: {} }; choices = {}; saveCorr(); recompute(); });
function ctlFor(s, tabId, blk) {
  const e = s.email;
  let kind = null;
  if (tabId === 'for' && (s.flagRight.for || corr.dec['egn:' + e])) kind = 'egn';
  else if (tabId === 'par' && (s.flagRight.par || corr.dec['child:' + e])) kind = 'child';
  else if ((s.act.orange || s.act.check || corr.dec['note:' + e]) && s.note0) kind = 'note';
  if (blk === 'no' && !(kind && corr.dec[kind + ':' + e])) kind = null;
  const grade = blk === 'check' || tabId === 'rev' || corr.ver[e] != null;
  return kind || grade ? { kind, grade } : null;
}
function reasonFor(s, c, r, tabId) {
  if (tabId === 'rev') return r.why.join('; ');
  const out = [];
  if (c.kind === 'egn') out.push('Чуждестранен с ЕГН (' + s.pidHint + ') - да се потвърди основанието за прием: по спогодба (т. 4) или постоянно пребиваващ (т. 5)');
  else if (c.kind === 'child') out.push((s.right.par ? s.right.par.child.replace('Дете: ', 'Дете: ') : '') + ' - правото по право е само до края на семестъра');
  else if (c.kind === 'note') out.push('Бележка на учебния отдел: „' + (s.note0 || '') + '“');
  if (c.grade && s.ver0 == null) out.push('Няма проверен успех във файла');
  return out.join('; ');
}
function ctlHtml(s, c) {
  let h = '';
  if (c.grade) h += `<label style="display:block;font-size:12.5px">Проверен успех<input type="text" inputmode="decimal" data-ver="${esc(s.email)}" value="${corr.ver[s.email] != null ? corr.ver[s.email] : ''}" placeholder="${s.ver0 != null ? fmt(s.ver0, 3) : 'въведете'}" style="margin-top:2px"></label>`;
  if (c.kind) {
    const v = corr.dec[c.kind + ':' + s.email] || '';
    h += `<label style="display:block;font-size:12.5px;margin-top:4px">${c.kind === 'egn' ? 'Основание за прием' : c.kind === 'child' ? 'Право по право' : 'Бележка'}<select data-dec="${c.kind}:${esc(s.email)}" style="margin-top:2px">${DECS[c.kind].map(o => `<option value="${o[0]}"${o[0] === v ? ' selected' : ''}>${esc(o[1])}</option>`).join('')}</select></label>`;
    if (v === 'reject' && s.ver == null && c.kind === 'note') h += '<small style="color:var(--or)">въведете проверения успех</small>';
  }
  return h;
}
$('view').addEventListener('change', e => {
  const d = e.target.closest('[data-dec]'), g = e.target.closest('[data-ver]');
  if (d) { if (d.value) corr.dec[d.dataset.dec] = d.value; else delete corr.dec[d.dataset.dec]; saveCorr(); recompute(); }
  if (g) { const x = parseFloat(String(g.value).replace(',', '.')); if (g.value === '') delete corr.ver[g.dataset.ver]; else if (isFinite(x) && x >= 2 && x <= 6) corr.ver[g.dataset.ver] = Math.round(x * 1000) / 1000; else { g.setCustomValidity('Успехът трябва да е между 2.00 и 6.00'); g.reportValidity(); g.addEventListener('input', () => g.setCustomValidity(''), { once: true }); return; } saveCorr(); recompute(); }
});
async function saveFile(buf, fn, msgEl) {
  let dl = null;
  try { if (window.claude && claude.use) dl = await claude.use('downloads'); } catch (e) {}
  if (dl) { await dl.save({ filename: fn, data: new Blob([buf]) }); msgEl.textContent = 'Файлът е свален.'; }
  else {
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); a.download = fn; document.body.appendChild(a); a.click(); a.remove();
    msgEl.textContent = 'Файлът е свален.';
  }
}

/* ---------- Excel ---------- */
const XC = { no: 'FFB3261E', chk: 'FFB8520F', flag: 'FF8A6A00', ch: 'FF1F5FA8' };
const BF = { no: 'FFFBE3E1', chk: 'FFFDE6D4', flag: 'FFFFF3CC', ch: 'FFE2EDF9' };
function sheetName(s) { return s.replace(/[:\\\/?*\[\]]/g, '').slice(0, 31); }
function addModelSheet(wb, name, m0) {
  const keep = m0.cols.map((c, i) => c[0] === 'Телефон' ? -1 : i).filter(i => i >= 0);
  const m = { ...m0, cols: keep.map(i => m0.cols[i]), blocks: m0.blocks.map(b => ({ ...b, rows: b.rows.map(r => ({ ...r, cells: keep.map(i => r.cells[i]) })) })) };
  const ws = wb.addWorksheet(sheetName(name));
  const ncol = m.cols.length + 2;
  ws.columns = m.cols.map(c => ({ width: c[1] + 2 })).concat([{ width: 70 }, { width: 34 }]);
  const t = ws.addRow([m.title]); t.font = { name: 'Arial', bold: true, size: 13, color: { argb: 'FF1F2A44' } };
  m.intro.forEach(p => { const r = ws.addRow([p]); r.font = { name: 'Arial', italic: true, size: 9, color: { argb: 'FF595959' } }; });
  m.blocks.forEach(b => {
    ws.addRow([]);
    const br = ws.addRow([b.label + (b.sub ? '   (' + b.sub + ')' : '')]);
    ws.mergeCells(br.number, 1, br.number, ncol);
    br.font = { name: 'Arial', bold: true, size: 11, color: { argb: 'FF1F2A44' } };
    br.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3E9C6' } };
    const hr = ws.addRow(m.cols.map(c => c[0]).concat(['Защо? (стъпки на решението)', 'Бележка на учебния отдел']));
    hr.eachCell(c => { c.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F2A44' } }; c.alignment = { wrapText: true, vertical: 'middle' }; });
    b.rows.forEach(r => {
      const cells = r.cells.map(c => (typeof c === 'string' && /^\d+(\.\d+)?$/.test(c)) ? Number(c) : c);
      const row = ws.addRow(cells.concat([r.why.map((w, i) => (i + 1) + ') ' + w).join('\n'), r.s.note || '-']));
      const col = XC[r.cls];
      if (r.orange) row.getCell(4).value = row.getCell(4).value + ' (с бележка)';
      row.eachCell({ includeEmpty: true }, (c, i) => {
        c.font = { name: 'Arial', size: 10, color: col ? { argb: col } : undefined };
        c.alignment = { vertical: 'top', wrapText: i === 4 || i > m.cols.length - 2 };
        c.border = { top: { style: 'thin', color: { argb: 'FFDDDDDD' } } };
      });
      [7, 8].forEach(i => { if (typeof row.getCell(i).value === 'number') row.getCell(i).numFmt = '0.00'; });
      const fb = r.orange ? 'flag' : r.badge;
      if (BF[fb]) row.getCell(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BF[r.badge] } };
    });
  });
  ws.views = [{ state: 'frozen', xSplit: 3, ySplit: 0 }];
}
async function exportXlsx() {
  const msg = $('expMsg'); msg.textContent = 'Подготвям файла…';
  try {
    if (typeof ExcelJS === 'undefined') throw { message: 'библиотеката за Excel не се зареди - проверете интернет връзката и презаредете страницата' };
    const wb = new ExcelJS.Workbook(); wb.creator = 'Стипендии УниБИТ';
    const s = wb.addWorksheet('Обобщение');
    s.columns = [{ width: 36 }, { width: 10 }, { width: 11 }, { width: 13 }, { width: 10 }, { width: 10 }, { width: 9 }, { width: 12 }, { width: 12 }];
    s.addRow(['Класиране за стипендии по ПМС 90 и Правилата на УниБИТ - зимен семестър 2026/2027']).font = { name: 'Arial', bold: true, size: 13, color: { argb: 'FF1F2A44' } };
    s.addRow(['Файл: ' + fileName + ' · изготвено: ' + new Date().toLocaleString('bg-BG')]).font = { name: 'Arial', italic: true, size: 9 };
    s.addRow([]);
    const h = s.addRow(['Стипендия', 'Бройки', 'Кандидати', 'Одобрени / с право', 'Резерва', 'Свободни', 'Избор', 'За проверка', 'Недопуснати']);
    h.eachCell(c => { c.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F2A44' } }; c.alignment = { wrapText: true }; });
    const q = E.quotas;
    [['По успех', E.succ, q.succ], ['Приоритетни ≥ ' + fmt(P.thr.prio), E.prio, q.prio], ['Приоритетни ≥ ' + fmt(P.thr.prioAlt) + ' (сравнение)', E.prioAlt, q.prio], ['По право - чуждестранни', E.rFor, null], ['По право - неравностойно', E.rDis, null], ['По право - майки и бащи', E.rPar, null], ['Ниски доходи', E.li, q.li], ['Значими постижения', E.ach, q.ach]].forEach(([n, v, qq]) => {
      const a = v.ok.length;
      s.addRow([n, qq == null ? '-' : qq, a + v.choice.length + v.check.length + v.no.length, qq == null ? a : Math.min(a, qq), qq == null ? '-' : Math.max(0, a - qq), qq == null ? '-' : Math.max(0, qq - a), v.choice.length, v.check.length, v.no.length]).font = { name: 'Arial', size: 10 };
    });
    s.addRow([]); s.addRow(['Получават поне една стипендия: ' + E.students.filter(x => x.got.length).length + ' от ' + E.students.length]).font = { name: 'Arial', bold: true };
    s.addRow(['Цветове: червено - недопуснат; оранжево - за проверка (извън класирането); жълто - класиран с бележка; синьо - с право на избор. Одобрените и резервите са без цвят.']).font = { name: 'Arial', size: 9, italic: true };
    const names = { succ: 'По успех', prio: 'Приоритетни ' + fmt(P.thr.prio), alt: 'Приоритетни ' + fmt(P.thr.prioAlt) + ' (сравн.)', for: 'По право - чуждестранни', dis: 'По право - неравностойно', par: 'По право - майки и бащи', li: 'Ниски доходи', ach: 'Значими постижения', cho: 'Избор на стипендия', rev: 'За проверка', nod: 'Недопуснати', all: 'Всички студенти' };
    MODELS.forEach(m => addModelSheet(wb, names[m.id], m.model));
    const r = wb.addWorksheet('Правила и параметри'); r.columns = [{ width: 46 }, { width: 70 }];
    r.addRow(['Правила и параметри, използвани за класирането']).font = { name: 'Arial', bold: true, size: 13, color: { argb: 'FF1F2A44' } };
    [['Основание', 'Правила за кандидатстване и класиране за стипендии, зимен семестър 2026/2027 (УниБИТ); ПМС № 90/2000'], ['Бройки по успех', q.succ ?? 'не са въведени'], ['Бройки приоритетни', q.prio ?? 'не са въведени'], ['Бройки ниски доходи', q.li ?? 'без ограничение'], ['Бройки значими постижения', q.ach ?? 'без ограничение'],
     ['Праг по успех', fmt(P.thr.succ)], ['Праг приоритетни (прилаган)', fmt(P.thr.prio) + ' (в текста на Правилата: 5.00)'], ['Праг приоритетни (сравнение)', fmt(P.thr.prioAlt)], ['Праг значими постижения', fmt(P.thr.ach)], ['Праг ниски доходи', fmt(P.thr.li)], ['Праг чуждестранни II+ курс', fmt(P.thr.foreign)],
     ['МРЗ', fmt(P.mwEur) + ' € (доходът във формуляра се приема в евро)'], ['Семестър', P.semStart + ' - ' + P.semEnd], ['Приоритетни направления', P.prioFields],
     ['Комбинации', 'по успех + приоритетни - и двете; по право + приоритетни - и двете; значими постижения + по успех/приоритетни - всички; по успех + ниски доходи - една по избор; по право (неравностойно, майки/бащи) + по успех - една по избор; чуждестранни по спогодба - не участват по успех'],
     ['Класиране', 'по „Успех след проверка“; равен успех - равно място; без проверен успех - „За проверка“']].forEach(x => { const row = r.addRow(x); row.font = { name: 'Arial', size: 10 }; row.getCell(2).alignment = { wrapText: true }; });
    r.addRow([]); r.addRow(['Речник за бележките на учебния отдел']).font = { name: 'Arial', bold: true };
    P.dict.filter(d => d.k).forEach(d => r.addRow([d.k, CORE.ACTIONS[d.a]]).font = { name: 'Arial', size: 10 });
    r.addRow([]); r.addRow(['Изборите на студентите']).font = { name: 'Arial', bold: true };
    E.choices.forEach(c => r.addRow([c.s.name, c.options.find(o => o[0] === c.cur)[1]]).font = { name: 'Arial', size: 10 });
    const lg = wb.addWorksheet('Корекции'); lg.columns = [{ width: 34 }, { width: 90 }];
    lg.addRow(['Корекции, нанесени в приложението след проверката на учебния отдел']).font = { name: 'Arial', bold: true, size: 13, color: { argb: 'FF1F2A44' } };
    const cl = corrList();
    if (!cl.length) lg.addRow(['Няма нанесени корекции.']); else cl.forEach(x => { const row = lg.addRow([x.s.name, x.txt]); row.font = { name: 'Arial', size: 10 }; row.getCell(2).alignment = { wrapText: true }; });
    const buf = await wb.xlsx.writeBuffer();
    await saveFile(buf, 'Класиране_стипендии_2026_2027.xlsx', msg);
    document.querySelector('.step[data-s="4"]').className = 'step done';
  } catch (err) {
    msg.textContent = err && err.code === 'declined' ? 'Свалянето е отказано.' : 'Неуспешно сваляне: ' + ((err && err.message) || err);
  }
}
$('exp').addEventListener('click', exportXlsx);

bindParams(); recompute();
}
