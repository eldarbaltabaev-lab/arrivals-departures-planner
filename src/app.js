'use strict';
/* Планировщик заездов и выездов.
   Читает Travel Calendar и VAF, распределяет пассажиров по ТС и водителям
   и собирает Excel «Прибытие и отправление». Всё работает в браузере. */

const $ = s => document.querySelector(s);
const pad = n => String(n).padStart(2, '0');
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

/* ---------- Даты и время ---------- */
// Excel-дата (число) → 'ГГГГ-ММ-ДД'
const dkey = n => { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n * 864e5)); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); };
const fmtD = k => k.split('-').reverse().join('.');
const hhmm = m => { m = ((Math.round(m) % 1440) + 1440) % 1440; return pad(Math.floor(m / 60)) + ':' + pad(m % 60); };
// Время (Excel-дробь или «ЧЧ:ММ») → минуты от полуночи
const tmin = v => { if (typeof v === 'number') return Math.round((v % 1) * 1440) % 1440; const m = /(\d{1,2}):(\d{2})/.exec(String(v || '')); return m ? +m[1] * 60 + +m[2] : null; };
// 'ГГГГ-ММ-ДД' → минуты от эпохи (UTC)
const D0 = d => Date.parse(d + 'T00:00:00Z') / 6e4;
const nextDay = d => new Date(D0(d) * 6e4 + 864e5).toISOString().slice(0, 10);
const nk = s => String(s).toLowerCase().replace(/[^\p{L}]/gu, '');
// Вместимость по модели
const cap = s => /Actors|Universe|IVECO/i.test(s) ? 40 : /Coaster/i.test(s) ? 22 : /Sprinter|Crafter/i.test(s) ? 18 : /Transit|H-350|Hiace/i.test(s) ? 14 : /Hilux|LC/i.test(s) ? 4 : 14;

/* ---------- Состояние ---------- */
const S = { cal: null, vaf: null, fleet: [], drv: [], disp: [], hdr: '', duty: {} };
let B = []; // рейсы
const W = [1, 2, 3, 4];
const PARAMS = ['off', 'stg', 'gap', 'mx', 'camps', 'wst', 'wen', 'disp'];

/* ---------- Навигация: раздел, заголовок и подзаголовок в шапке ---------- */
function go(v) {
  document.querySelectorAll('.view').forEach(e => {
    const on = e.dataset.v === v; e.classList.toggle('on', on);
    if (on) { $('#ptitle').textContent = e.dataset.t; $('#psub').textContent = e.dataset.s; }
  });
  document.querySelectorAll('#side nav button').forEach(b => b.classList.toggle('on', b.dataset.v === v));
  $('#xl').hidden = v !== 'res' || !B.length;
  $('#stats').hidden = v !== 'res';
  window.scrollTo(0, 0);
}
document.addEventListener('click', e => {
  const b = e.target.closest('#side nav button, [data-go]');
  if (b) go(b.dataset.v || b.dataset.go);
});

/* ---------- Всплывающее сообщение (как в ADR Turan) ---------- */
function toast(t) { const e = $('#toast'); e.textContent = t; e.style.display = 'block'; clearTimeout(toast.h); toast.h = setTimeout(() => e.style.display = 'none', 3200); }

/* ---------- Тема: светлая по умолчанию, тёмная по кнопке; выбор запоминается ---------- */
const ICO = {
  moon: '<path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
  alert: '<path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><path d="M12 9v4M12 17h.01"/>',
  x: '<path d="M18 6L6 18M6 6l12 12"/>',
};
const ico = (n, cls) => `<svg class="i${cls ? ' ' + cls : ''}" viewBox="0 0 24 24" aria-hidden="true">${ICO[n] || ''}</svg>`;
function setTheme(t) {
  if (t) document.documentElement.dataset.theme = t; else delete document.documentElement.dataset.theme;
  try { if (t) localStorage.setItem('pl-theme', t); else localStorage.removeItem('pl-theme'); } catch (e) {}
  $('#theme').innerHTML = ico(t === 'dark' ? 'sun' : 'moon'); $('#theme').title = t === 'dark' ? 'Светлая тема' : 'Тёмная тема';
}
setTheme((() => { try { return localStorage.getItem('pl-theme') || ''; } catch (e) { return ''; } })());
$('#theme').onclick = () => setTheme(document.documentElement.dataset.theme === 'dark' ? '' : 'dark');

/* ---------- Чтение файлов ---------- */
const rd = f => new Promise((ok, er) => { const r = new FileReader(); r.onload = e => { try { ok(XLSX.read(e.target.result, { type: 'array' })); } catch (x) { er(x); } }; r.onerror = er; r.readAsArrayBuffer(f); });
const rows = ws => XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });

// Travel Calendar: листы «Отправление» и «Прибытие», блоки по датам
function parseCal(wb) {
  const out = [];
  let found = 0;
  for (const [sh, dir] of [['Отправление', 'dep'], ['Прибытие', 'arr']]) {
    const ws = wb.Sheets[sh]; if (!ws) continue; found++;
    let d = null, bt = 0;
    for (const r of rows(ws)) {
      const b = r[1];
      if (typeof b === 'string' && /^Дата/.test(b) && typeof r[2] === 'number') { d = dkey(r[2]); bt = tmin(r[6]) || 0; continue; }
      if (!d || typeof b !== 'string' || !b.trim() || /^ФИО|FULL/i.test(b)) continue;
      const tr = String(r[4]).trim(); if (!tr) continue;
      const loc = /МЕСТН/i.test(tr);
      out.push({ date: d, dir, name: b.trim(), id: r[2], tr: loc ? 'МЕСТНЫЙ' : tr.toUpperCase().replace(/\s/g, ''),
        to: String(r[5] || '').trim(), t: loc ? null : tmin(r[6]), shift: loc ? String(r[6]).trim().toUpperCase() : '', bt });
    }
  }
  if (!found) throw new Error('нет листов «Отправление» и «Прибытие»');
  return out;
}

// VAF: колонки ищутся по заголовкам «ФИО», «Организация», «Дата прибытия», «Дата отбытия», «Статус».
// Дата в виде «ДД.ММ.ГГГГ ЧЧ:ММ». Время 00:00 в выгрузке означает «время не указано».
function parseVAF(wb) {
  const out = [], seen = new Set(); let noTime = 0, notOk = 0;
  const pd = s => { const m = /(\d{2})\.(\d{2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/.exec(String(s)); return m ? { d: m[3] + '-' + m[2] + '-' + m[1], t: m[4] ? +m[4] * 60 + +m[5] : null } : null; };
  const all = rows(wb.Sheets[wb.SheetNames[0]]);
  const hi = all.slice(0, 10).findIndex(r => r.some(v => /^ФИО$/i.test(String(v).trim())));
  if (hi < 0) throw new Error('не найдена строка заголовков с колонкой «ФИО»');
  const H = all[hi].map(v => String(v).trim().toLowerCase());
  const col = re => H.findIndex(h => re.test(h));
  const cN = col(/^фио$/), cO = col(/^организация/), cA = col(/дата прибытия/), cD = col(/дата (отбытия|убытия|отъезда|выезда)/), cS = col(/^статус/);
  if (cA < 0 && cD < 0) throw new Error('нет колонок «Дата прибытия» и «Дата отбытия»');
  for (const r of all.slice(hi + 1)) {
    const nm = String(r[cN] || '').trim(); if (!nm) continue;
    if (cS >= 0 && String(r[cS]).trim() && !/^согласован/i.test(String(r[cS]).trim())) { notOk++; continue; }
    const org = cO >= 0 ? String(r[cO] || '').trim() : '';
    for (const [i, dir] of [[cA, 'arr'], [cD, 'dep']]) {
      if (i < 0 || String(r[i]).trim() === '') continue;
      const x = pd(r[i]);
      if (!x || !x.t) { noTime++; continue; }
      const k = x.d + dir + nk(nm); if (seen.has(k)) continue; seen.add(k);
      out.push({ date: x.d, dir, name: nm, id: org, tr: '', to: '', t: x.t, shift: '', vaf: 1 });
    }
  }
  return { list: out, noTime, notOk };
}

// Справочник: лист «ИНФ» (B — ТС, C — водители, D — диспетчеры).
// Если его нет — берём что можно из готового файла «Рассылка на SITE».
function parseTpl(wb) {
  const ws = wb.Sheets['ИНФ'], m = wb.Sheets['Рассылка на SITE'];
  const f = [], dr = [], di = [];
  if (ws) {
    const g = c => ws[c] && ws[c].v != null ? String(ws[c].v).trim() : '';
    for (let r = 2; r <= 300; r++) {
      const b = g('B' + r), c = g('C' + r), d = ws['D' + r];
      if (b) { const p = b.split(/\s+/), code = p.pop(); f.push(code + ' | ' + p.join(' ') + ' | ' + cap(b)); }
      if (c) dr.push(c);
      if (d && typeof d.v === 'string' && d.v.trim()) di.push(d.v.trim());
    }
  } else if (m) {
    const seenV = new Set();
    for (const r of rows(m)) for (const c0 of [1, 9]) {
      if (!/Транспорт|Car/i.test(String(r[c0] || ''))) continue;
      const v = String(r[c0 + 1] || '').trim(), d = String(r[c0 + 3] || '').trim();
      if (v && !seenV.has(v)) { seenV.add(v); f.push(v + ' |  | 14'); }
      if (d) dr.push(d);
    }
    const k1 = m.K1 && m.K1.v ? String(m.K1.v).trim() : ''; if (k1) di.push(k1);
    if (!f.length && !dr.length) throw new Error('нет листа «ИНФ» и не найдено ни одного ТС или водителя');
  } else throw new Error('нет листа «ИНФ»');
  if (m && m.B1) S.hdr = String(m.B1.v);
  const known = new Set($('#fleet').value.split('\n').map(l => l.split('|')[0].trim()).filter(Boolean));
  const add = f.filter(l => !known.has(l.split('|')[0].trim()));
  $('#fleet').value = [$('#fleet').value.trim(), ...add].filter(Boolean).join('\n');
  dr.forEach(n => addD(n, '')); drvRender();
  S.disp = [...new Set([...S.disp, ...di])]; fillDisp(); fleetCount(); save();
  return `${f.length} ТС, ${new Set(dr.map(nk)).size} водителей` + (ws ? '' : ' (без листа «ИНФ»: вместимость 14, проверьте)');
}

function fillDisp() {
  $('#displ').innerHTML = S.disp.map(d => `<option value="${esc(d)}">`).join('');
  if (!$('#disp').value && S.disp.length) $('#disp').value = S.disp[0];
}
function fleetCount() { const n = $('#fleet').value.split('\n').filter(l => l.split('|')[0].trim()).length; $('#fcnt').textContent = n || '0'; }

/* ---------- Сохранение ---------- */
function save() {
  try {
    const p = {}; PARAMS.forEach(k => p[k] = $('#' + k).value);
    localStorage.setItem('pl', JSON.stringify({ f: $('#fleet').value, d: S.drv, di: S.disp, h: S.hdr, p }));
  } catch (e) {}
}
function restore() {
  try {
    const o = JSON.parse(localStorage.getItem('pl') || 'null'); if (!o) return;
    $('#fleet').value = o.f || '';
    S.drv = typeof o.d === 'string' ? o.d.split('\n').filter(Boolean).map(n => ({ name: n.trim(), w: '' })) : (o.d || []);
    S.disp = o.di || []; S.hdr = o.h || '';
    if (o.p) PARAMS.forEach(k => { if (o.p[k] != null && o.p[k] !== '') $('#' + k).value = o.p[k]; });
  } catch (e) {}
}

/* ---------- Водители ---------- */
const wopt = v => '<option value="">без вахты</option>' + W.map(n => `<option${v == n ? ' selected' : ''}>${n}</option>`).join('');
const onDuty = (x, d) => !x.w || (S.duty[d] || W).includes(+x.w);
$('#dw').innerHTML = $('#dbw').innerHTML = wopt('');

function addD(name, w) {
  name = String(name).replace(/\s+/g, ' ').trim(); if (!name) return 0;
  const e = S.drv.find(d => nk(d.name) === nk(name));
  if (e) { if (w) e.w = w; return 0; }
  S.drv.push({ name, w: w || '' }); return 1;
}
function drvRender() {
  S.drv.sort((a, b) => (a.w || '9').localeCompare(b.w || '9') || a.name.localeCompare(b.name));
  $('#vk').innerHTML = [...W, ''].map(w => { const n = S.drv.filter(d => d.w == w).length; return n ? `<span class="c a">${w ? 'Вахта ' + w : 'Без вахты'}: ${n}</span>` : ''; }).join('') || '<span class="c n">список пуст</span>';
  $('#b-drv').textContent = S.drv.length || '';
  $('#dt').innerHTML = S.drv.map((d, i) => `<tr><td>${esc(d.name)}</td><td><select data-i="${i}" aria-label="Вахта">${wopt(d.w)}</select></td><td><button class="b g s ic" data-x="${i}" title="Удалить" type="button">${ico('x', 'sm')}</button></td></tr>`).join('');
  save();
}
$('#dt').onchange = e => { const i = e.target.dataset.i; if (i != null) { S.drv[i].w = e.target.value; drvRender(); } };
$('#dt').onclick = e => { const i = e.target.closest('[data-x]')?.dataset.x; if (i != null) { S.drv.splice(i, 1); drvRender(); } };
$('#da').onclick = () => { addD($('#dn').value, $('#dw').value); $('#dn').value = ''; drvRender(); $('#dn').focus(); };
$('#dn').onkeydown = e => { if (e.key === 'Enter') $('#da').click(); };
$('#dba').onclick = () => {
  let n = 0;
  $('#db').value.split('\n').forEach(l => { const p = l.split(/[;\t]/), w = (p[1] || '').trim(); n += addD(p[0], /^[1-4]$/.test(w) ? w : $('#dbw').value); });
  $('#db').value = ''; drvRender(); toast('Добавлено водителей: ' + n);
};
$('#dcl').onclick = () => { if (S.drv.length && confirm('Удалить всех водителей из списка?')) { S.drv = []; drvRender(); } };

/* ---------- Период и вахты ---------- */
function renderDuty() {
  const f = $('#from').value, t = $('#to').value, el = $('#duty'), hint = $('#hint');
  el.innerHTML = ''; hint.textContent = ''; $('#dutyc').hidden = true;
  if (!f || !t) return;
  if (t < f) { hint.textContent = 'Дата «по» раньше даты «с».'; return; }
  const ws = $('#wst').value || '17:00', we = $('#wen').value || '12:00';
  hint.textContent = f === t
    ? `Берётся весь день ${fmtD(f)}, 00:00–23:59. Поля «Первый день» и «Последний день» действуют, только когда даты разные.`
    : `Берутся: ${fmtD(f)} — с ${ws} до 23:59, ${fmtD(t)} — с 00:00 до ${we}` + (t > nextDay(f) ? ', даты между ними — целиком.' : '.');
  const ds = []; for (let d = f; d <= t; d = nextDay(d)) ds.push(d);
  $('#dutyc').hidden = false;
  el.innerHTML = ds.map(d => `<div><b>${fmtD(d)}</b>${W.map(w => `<label><input type="checkbox" data-d="${d}" data-w="${w}"${(S.duty[d] || W).includes(w) ? ' checked' : ''}>${w}</label>`).join('')}</div>`).join('');
}
$('#duty').onchange = e => { const x = e.target, d = x.dataset.d; if (!d) return; const s = new Set(S.duty[d] || W); x.checked ? s.add(+x.dataset.w) : s.delete(+x.dataset.w); S.duty[d] = [...s].sort(); };
['#from', '#to', '#wst', '#wen'].forEach(s => $(s).addEventListener('change', renderDuty));
PARAMS.forEach(k => $('#' + k).addEventListener('change', save));
$('#fleet').addEventListener('change', () => { fleetCount(); save(); });

restore(); fillDisp(); drvRender(); fleetCount(); go('files');

/* ---------- Загрузка ---------- */
async function load(input, fn) {
  const f = input.files[0]; if (!f) return;
  const box = input.closest('.drop'), st = box.querySelector('.st');
  box.classList.remove('ok', 'err'); st.textContent = 'читаю…';
  await new Promise(r => setTimeout(r, 30));
  try { st.textContent = f.name + ' — ' + fn(await rd(f)); box.classList.add('ok'); }
  catch (e) { st.textContent = 'Ошибка: ' + (e.message || e); box.classList.add('err'); }
  $('#b-files').textContent = ((S.cal ? 1 : 0) + (S.vaf ? 1 : 0)) + '/2';
}
$('#fc').onchange = e => load(e.target, wb => {
  S.cal = parseCal(wb);
  const ds = [...new Set(S.cal.map(x => x.date))].sort(), t = new Date().toISOString().slice(0, 10), n = ds.find(x => x >= t) || ds[0];
  if (n && !$('#from').value) { $('#from').value = $('#to').value = n; renderDuty(); }
  return S.cal.length + ' записей, ' + ds.length + ' дат';
});
$('#fv').onchange = e => load(e.target, wb => {
  const r = parseVAF(wb); S.vaf = r.list;
  const a = r.list.filter(x => x.dir === 'arr').length;
  return `${a} заездов, ${r.list.length - a} выездов` + (r.noTime ? `; без времени (пропущено): ${r.noTime}` : '') + (r.notOk ? `; не согласовано: ${r.notOk}` : '');
});
$('#ft').onchange = e => load(e.target, parseTpl);
// Перетаскивание файла на карточку
document.querySelectorAll('.drop').forEach(d => {
  d.addEventListener('dragover', e => { e.preventDefault(); d.classList.add('over'); });
  d.addEventListener('dragleave', () => d.classList.remove('over'));
  d.addEventListener('drop', () => d.classList.remove('over'));
});

/* ---------- Распределение ---------- */
function run() {
  const f = $('#from').value, t = $('#to').value, off = +$('#off').value || 0, gap = +$('#gap').value || 180, mx = +$('#mx').value || 2;
  if (!S.cal && !S.vaf) return toast('Сначала загрузите Travel Calendar и/или VAF.');
  if (!f || !t) return toast('Укажите даты.');
  if (t < f) return toast('Дата «по» раньше даты «с».');
  S.fleet = $('#fleet').value.split('\n').map(l => l.split('|').map(s => s.trim())).filter(a => a[0]).map(a => ({ code: a[0], model: a[1] || '', cap: +a[2] || 14 }));
  const ws0 = tmin($('#wst').value) ?? 1020, we0 = tmin($('#wen').value) ?? 720;

  // Период: один день — целиком; иначе первый день с ws0, последний до we0
  const inR = x => {
    if (x.date < f || x.date > t) return false;
    if (f === t) return true;
    const a = x.t != null ? x.t : (x.bt || 0);
    return x.date === f ? a >= ws0 : x.date === t ? a <= we0 : true;
  };
  const cal = (S.cal || []).filter(inR), vaf = (S.vaf || []).filter(inR);

  // Расписание поездов из календаря: дата+направление+время → поезд и частые направления
  const sch = {}, dirs = {}, seen = new Set(cal.map(x => x.date + x.dir + nk(x.name)));
  cal.forEach(x => {
    if (x.t != null && x.tr !== 'МЕСТНЫЙ') {
      const k = x.date + x.dir + x.t; sch[k] = sch[k] || x.tr;
      if (x.to) { dirs[k] = dirs[k] || {}; dirs[k][x.to] = (dirs[k][x.to] || 0) + 1; }
    }
  });
  // VAF: добавляем тех, кого нет в календаре, и привязываем к поезду по времени
  const items = [...cal];
  for (const v0 of vaf) {
    if (seen.has(v0.date + v0.dir + nk(v0.name))) continue;
    const v = { ...v0 }, k = v.date + v.dir + v.t, dq = dirs[k];
    v.tr = sch[k] || 'ВНЕ ГРАФИКА';
    v.to = dq ? Object.entries(dq).sort((a, b) => b[1] - a[1])[0][0] : '';
    items.push(v);
  }

  // Группы: дата | направление | поезд (или смена местных, или время)
  const G = {};
  for (const x0 of items) {
    const x = { ...x0 }, loc = x.tr === 'МЕСТНЫЙ', num = (x.tr.match(/\d+/) || [''])[0];
    if (loc) x.t = /NIGHT/.test(x.shift) ? 1140 : 420;
    const k = [x.date, x.dir, loc ? 'L' + x.shift : num ? num.padStart(3, '0') : 'X' + x.t, x.t].join('|');
    (G[k] = G[k] || { date: x.date, dir: x.dir, tr: x.tr, t: x.t, shift: x.shift, loc, pax: [] }).pax.push(x);
  }
  const gs = Object.values(G);
  // Время подачи: отправление — поезд минус off (вниз до 10 мин), прибытие — поезд минус 30
  gs.forEach(g => { const d = D0(g.date); g.start = g.loc || g.tr === 'ВНЕ ГРАФИКА' ? d + g.t : g.dir === 'dep' ? Math.floor((d + g.t - off) / 10) * 10 : d + g.t - 30; });
  gs.sort((a, b) => a.start - b.start);

  // Жадное назначение ТС и водителей
  const vb = {}, db = {}, dc = {}, dn = {};
  const free = (m, k, s) => (m[k] || []).every(e => s >= e[1] || s + gap <= e[0]);
  B = [];
  for (const g of gs) {
    const rem = [...g.pax].sort((a, b) => (a.to || '').localeCompare(b.to || ''));
    if (g.tr === 'ВНЕ ГРАФИКА') { B.push({ date: g.date, dir: g.dir, tr: g.tr, t: g.t, loc: false, shift: '', start: g.start, pax: rem, veh: '', drv: '' }); continue; }
    while (rem.length) {
      const fv = S.fleet.filter(v => free(vb, v.code, g.start));
      const v = fv.filter(v => v.cap >= rem.length).sort((a, b) => a.cap - b.cap)[0] || fv.sort((a, b) => b.cap - a.cap)[0];
      const dd = S.drv.filter(x => onDuty(x, g.date) && free(db, x.name, g.start) && (dc[x.name + g.date] || 0) < mx).sort((a, b) => (dn[a.name] || 0) - (dn[b.name] || 0))[0], d = dd ? dd.name : '';
      const pax = rem.splice(0, v ? Math.min(v.cap, rem.length) : rem.length);
      B.push({ date: g.date, dir: g.dir, tr: g.tr, t: g.t, loc: g.loc, shift: g.shift, start: g.start, pax, veh: v ? v.code : '', drv: d });
      if (v) (vb[v.code] = vb[v.code] || []).push([g.start, g.start + gap]);
      if (d) { (db[d] = db[d] || []).push([g.start, g.start + gap]); dc[d + g.date] = (dc[d + g.date] || 0) + 1; dn[d] = (dn[d] || 0) + 1; }
    }
  }
  $('#b-res').textContent = B.length || '';
  render(); go('res');
}
$('#go').onclick = run;

/* ---------- Результат ---------- */
function stats() {
  if (!B.length) { $('#stats').innerHTML = ''; return; }
  const sum = dir => B.filter(b => b.dir === dir).reduce((s, b) => s + b.pax.length, 0);
  const nw = document.querySelectorAll('.trip.has-w').length;
  $('#stats').innerHTML = [['Отправление', sum('dep') + ' чел.'], ['Прибытие', sum('arr') + ' чел.'], ['Рейсов', B.length], ['С замечаниями', nw, nw ? 'w' : '']]
    .map(([l, v, c]) => `<div class="kp ${c || ''}">${l}<b>${v}</b></div>`).join('');
}

function render() {
  const el = $('#res');
  if (!B.length) { el.innerHTML = '<div class="empty">На выбранные даты данных нет.</div>'; stats(); return; }
  const vo = '<option value="">— ТС —</option>' + S.fleet.map(v => `<option value="${esc(v.code)}">${esc(v.code)}${v.model ? ' ' + esc(v.model) : ''} · ${v.cap}</option>`).join('');
  const dO = '<option value="">— водитель —</option>' + S.drv.map(d => `<option value="${esc(d.name)}">${esc(d.name)}${d.w ? ' · вахта ' + d.w : ''}</option>`).join('');
  let h = '';
  for (const d of [...new Set(B.map(b => b.date))].sort()) for (const dir of ['dep', 'arr']) {
    const ix = B.map((b, i) => i).filter(i => B[i].date === d && B[i].dir === dir).sort((a, b) => B[a].start - B[b].start);
    if (!ix.length) continue;
    h += `<h3>${fmtD(d)} · ${dir === 'dep' ? 'Отправление' : 'Прибытие'} <span class="cnt">${ix.reduce((s, i) => s + B[i].pax.length, 0)} чел.</span><span class="cnt">${ix.length} рейс.</span></h3>`;
    for (const i of ix) {
      const b = B[i];
      const title = b.loc ? esc(b.shift) : b.tr === 'ВНЕ ГРАФИКА' ? 'VAF без поезда' + (b.t ? ' ' + hhmm(b.t) : '') : 'Поезд ' + esc(b.tr) + ' · ' + hhmm(b.t);
      h += `<div class="trip" data-i="${i}"><div class="hd"><span class="nm">${title}</span><span class="c n" id="c${i}"></span>` +
        `<select class="v" aria-label="Транспорт">${vo}</select><select class="dr" aria-label="Водитель">${dO}</select>` +
        (dir === 'dep' ? `<label class="tm">выезд${b.start < D0(b.date) ? ' (накануне)' : ''}<input type="time" class="t1" value="${hhmm(b.start)}"></label>` : '') +
        `</div><div class="wr" id="w${i}"></div><details><summary>Пассажиры (${b.pax.length})</summary><ol>${b.pax.map(p => `<li>${esc(p.name)} <span class="mut">${esc(p.id)} ${esc(p.to)}</span></li>`).join('')}</ol></details></div>`;
    }
  }
  el.innerHTML = h;
  B.forEach((b, i) => { const e = el.querySelector(`[data-i="${i}"]`); e.querySelector('.v').value = b.veh; e.querySelector('.dr').value = b.drv; });
  warn();
}

function warn() {
  const gap = +$('#gap').value || 180, fm = {}, dm = {};
  S.fleet.forEach(v => fm[v.code] = v); S.drv.forEach(d => dm[d.name] = d);
  B.forEach((b, i) => {
    const w = [], c = fm[b.veh] ? fm[b.veh].cap : 0, out = b.tr === 'ВНЕ ГРАФИКА';
    if (!b.veh) w.push(out ? 'поезда с таким временем нет в календаре — выберите ТС и водителя вручную' : 'нет свободного ТС');
    else if (b.pax.length > c) w.push(`мест ${c}, пассажиров ${b.pax.length}`);
    if (!b.drv && !(out && !b.veh)) w.push('нет водителя');
    B.forEach((o, j) => {
      if (j !== i && Math.abs(o.start - b.start) < gap) {
        const l = (o.dir === 'dep' ? 'отпр. ' : 'приб. ') + hhmm(o.start);
        if (b.veh && o.veh === b.veh) w.push(`ТС ${b.veh} занято: ${l}`);
        if (b.drv && o.drv === b.drv) w.push(`водитель занят: ${l}`);
      }
    });
    if (dm[b.drv] && !onDuty(dm[b.drv], b.date)) w.push('вахта ' + dm[b.drv].w + ' в этот день не на смене');
    $('#c' + i).textContent = `${b.pax.length}${c ? ' / ' + c : ''} чел.`;
    $('#w' + i).innerHTML = w.map(x => `<span class="c r">${ico('alert', 'sm')}${esc(x)}</span>`).join('');
    $('#w' + i).closest('.trip').classList.toggle('has-w', !!w.length);
  });
  stats();
}

$('#res').addEventListener('change', e => {
  const k = e.target.closest('.trip'); if (!k) return;
  const b = B[+k.dataset.i], x = e.target;
  if (x.matches('.v')) b.veh = x.value;
  else if (x.matches('.dr')) b.drv = x.value;
  else if (x.matches('.t1') && x.value) {
    const [h, m] = x.value.split(':').map(Number), d = D0(b.date), v = h * 60 + m, c = [d - 1440 + v, d + v];
    b.start = Math.abs(c[0] - b.start) < Math.abs(c[1] - b.start) ? c[0] : c[1];
    return render();
  }
  warn();
});

/* ---------- Экспорт в Excel ---------- */
$('#xl').onclick = async () => {
  if (!B.length) return;
  const camps = $('#camps').value.split(',').map(s => s.trim()).filter(Boolean).slice(0, 3), stg = +$('#stg').value || 10, L = [], R = [], dates = [...new Set(B.map(b => b.date))].sort();
  for (const dir of ['dep', 'arr']) {
    const o = dir === 'dep' ? L : R;
    for (const d of dates) {
      const bs = B.filter(b => b.date === d && b.dir === dir).sort((a, b) => a.start - b.start);
      if (!bs.length) continue;
      o.push({ k: 'date', d });
      for (const b of bs) {
        o.push({ k: 'car', veh: b.veh, drv: b.drv });
        if (dir === 'dep') { o.push({ k: 'camp' }); o.push({ k: 'time', m: b.start }); }
        b.pax.forEach((p, i) => o.push({ k: 'pax', v: [i + 1, p.name, p.id, p.tr === 'ВНЕ ГРАФИКА' ? '' : p.tr, p.to, b.loc ? b.shift : hhmm(p.t)] }));
      }
    }
  }
  const T = 'Times New Roman', th = { style: 'thin', color: { argb: 'FF8EA0B5' } }, BD = { top: th, left: th, bottom: th, right: th };
  const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('Рассылка на SITE', { views: [{ state: 'frozen', ySplit: 3, showGridLines: false }], pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
  ws.columns = [4.7, 50.9, 34.8, 20.7, 33.9, 21.8, 3, 3, 4.9, 52, 35.1, 20.7, 33.6, 23.1, 3, 14, 14, 3, 14, 14].map(width => ({ width }));
  const st = (c, o) => { c.font = { name: o.f || 'Cambria', size: o.sz || 11, bold: !!o.b, color: { argb: 'FF' + (o.col || '000000') } }; c.alignment = { horizontal: o.h || 'center', vertical: 'middle', wrapText: !!o.w }; c.border = BD; if (o.fl) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + o.fl } }; if (o.nf) c.numFmt = o.nf; };
  const put = (r, c, v, o, c2) => { const x = ws.getCell(r, c); x.value = v; st(x, o); if (c2) ws.mergeCells(r, c, r, c2); };
  const H1 = { f: T, sz: 14, b: 1, col: '1F3864', fl: 'EAF1F8' }, H2 = { f: T, sz: 14, b: 1, col: 'FFFFFF', fl: '44546A', w: 1 }, SM = { f: T, sz: 10, col: '4472C4', fl: 'E7E6E6' };
  put(1, 1, S.hdr || 'Жауапты диспетчер/Ответственный диспетчер/Responsible dispatcher', H1, 6); put(1, 9, 'Диспетчер/Dispatcher', H1, 10); put(1, 11, $('#disp').value, H1, 14);
  put(2, 1, 'ЖӨНЕЛТУ/ ОТПРАВЛЕНИЕ/ DEPARTURE', { ...H2, sz: 16 }, 6); put(2, 9, 'КЕЛУ/ ПРИБЫТИЕ/ ARRIVAL', { ...H2, sz: 16 }, 14);
  put(2, 16, 'SUMMARY пассажиры', SM, 17); put(2, 19, 'SUMMARY транспорт', SM, 20);
  for (const c0 of [1, 9]) ['№', 'АТЫ-ЖӨНІ/ФИО/\nFULL NAME', 'ТАБЕЛЬНЫЙ НОМЕР/\nКОМПАНИЯ/ COMPANY', 'ПОЕЗД/\nTRAIN', 'НАПРАВЛЕНИЕ/\nDIRECTION', 'ВРЕМЯ/\nTIME'].forEach((t, i) => put(3, c0 + i, t, i ? H2 : { ...H2, sz: 11 }));
  [[16, 'Отправление'], [17, 'Прибытие'], [19, 'Отправление'], [20, 'Прибытие']].forEach(([c, t]) => put(3, c, t, SM));
  ws.getRow(1).height = ws.getRow(2).height = 24.9; ws.getRow(3).height = 63;
  const FD = 'FBE5D6', FC = 'DDEBF7', FG = 'E2EFDA', tm = m => (((Math.round(m) % 1440) + 1440) % 1440) / 1440;
  const wr = (r, o, c0) => {
    put(r, c0, o.k === 'pax' ? o.v[0] : null, {});
    if (o.k === 'date') { const d = o.d; put(r, c0 + 1, 'Күн/Дата/Date', { f: T, sz: 14, b: 1, h: 'left', fl: FD }); put(r, c0 + 2, new Date(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8))), { f: T, sz: 14, b: 1, fl: FD, nf: 'd mmm yyyy "г."' }, c0 + 5); }
    else if (o.k === 'car') { put(r, c0 + 1, 'Көлік/Транспорт/Car', { f: T, sz: 12, b: 1, h: 'left', fl: FC }); put(r, c0 + 2, o.veh, { f: T, sz: 14, b: 1, fl: FC }); put(r, c0 + 3, 'Водитель', { f: T, sz: 14, b: 1, fl: FC }); put(r, c0 + 4, o.drv, { f: T, sz: 16, b: 1, fl: FC }, c0 + 5); }
    else if (o.k === 'camp') { put(r, c0 + 1, 'Вахта қалашығы/ Вахтовый городок/ Camp', { f: T, sz: 12, b: 1, h: 'left', fl: FG, w: 1 }); [0, 1, 2].forEach(i => put(r, c0 + 2 + i, camps[i] || '', { f: T, sz: 14, b: 1, fl: FG }, i === 2 ? c0 + 5 : 0)); }
    else if (o.k === 'time') { put(r, c0 + 1, 'Шығу уақыты/Время выезда/Departure time', { f: T, sz: 12, b: 1, h: 'left', fl: FG, w: 1 }); [0, 1, 2].forEach(i => put(r, c0 + 2 + i, camps[i] ? tm(o.m + i * stg) : '', { f: T, sz: 14, b: 1, fl: FG, nf: 'hh:mm' }, i === 2 ? c0 + 5 : 0)); }
    else o.v.slice(1).forEach((v, i) => put(r, c0 + 1 + i, v, { h: i ? 'center' : 'left' }));
  };
  for (let i = 0; i < Math.max(L.length, R.length); i++) { const r = 4 + i; ws.getRow(r).height = 24.9; if (L[i]) wr(r, L[i], 1); if (R[i]) wr(r, R[i], 9); }
  const cp = a => a.filter(o => o.k === 'pax').length, cv = a => a.filter(o => o.k === 'car').length, S4 = { f: T, sz: 10, b: 1 };
  put(4, 16, { formula: 'COUNT(A:A)', result: cp(L) }, { ...S4, fl: 'C5E0B4' }); put(4, 17, { formula: 'COUNT(I:I)', result: cp(R) }, { ...S4, fl: FD });
  put(4, 19, { formula: 'COUNTIF(D:D,"Водитель")', result: cv(L) }, { ...S4, fl: 'C5E0B4' }); put(4, 20, { formula: 'COUNTIF(L:L,"Водитель")', result: cv(R) }, { ...S4, fl: FD });
  put(5, 16, { formula: 'SUM(P4:Q4)', result: cp(L) + cp(R) }, S4); put(5, 19, { formula: 'SUM(S4:T4)', result: cv(L) + cv(R) }, S4);
  const a = $('#from').value, b = $('#to').value;
  const name = `Прибытие_и_отправление_${a.slice(8)}_${a.slice(5, 7)}-${b.slice(8)}_${b.slice(5, 7)}_${b.slice(0, 4)}.xlsx`;
  const buf = await wb.xlsx.writeBuffer(), k = document.createElement('a');
  k.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  k.download = name; document.body.appendChild(k); k.click(); k.remove();
};
