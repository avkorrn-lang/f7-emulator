'use strict';
/* Эмулятор Ф7: логика интерфейса.

Простой и дружелюбный путь правки:
  1) кликнул по ячейке отчёта -> СРАЗУ открыт исходник МО,
     подсвечено место, откуда данные берутся сейчас (зелёным);
  2) кликнул по другой ячейке исходника -> появились предложения;
  3) нажал «Применить ко всем МО» -> правка сохранена в профиль-файл JSON,
     отчёты пересчитаны, возврат к отчёту.

Форма отчёта: шапка + строка МО (просто «МО» — без уточнения, потому что
любая правка применяется сразу ко всем МО).
*/

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g,
  c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmtNum = v => (typeof v === 'number' ? (Math.round(v * 100) / 100).toLocaleString('ru-RU') : v);

function colLetter(i) {
  let s = '';
  i += 1;
  while (i > 0) {
    const r = (i - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    i = Math.floor((i - 1) / 26);
  }
  return s;
}
const cellAddr = (row, col) => colLetter(col) + (row + 1);

let STATE = null;      // /api/state
let GRIDS = {};        // key -> {grid, error, ...}
let CUR_REPORT = null;
let CUR_CELL = null;   // {key, params, label, value} выбранной ячейки отчёта
let CUR_HIGHLIGHTS = [];  // места, откуда сейчас берутся данные
let SRC = null;        // контекст редактирования: {mask, field, files, file, sheet, grid}

async function api(path, opts) {
  const r = await fetch(path, opts);
  let j = null;
  try { j = await r.json(); } catch (e) { j = { error: 'некорректный ответ ' + r.status }; }
  if (!r.ok && !j.error) j.error = 'HTTP ' + r.status;
  return j;
}
const post = (path, body) => api(path, {
  method: 'POST', headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify(body || {}),
});

function toast(msg, err) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.toggle('err', !!err);
  t.classList.remove('hidden');
  clearTimeout(toast._t);
  toast._t = setTimeout(() => t.classList.add('hidden'), 4200);
}
function status(msg, err) {
  $('statusline').innerHTML = err ? `<span class="err">${esc(msg)}</span>`
    : `<span class="ok">${esc(msg)}</span>`;
}

/* ================= инициализация ================= */

async function init() {
  STATE = await api('/api/state');
  fillHeader();
  if (STATE.settings.current_folder) {
    await recalcAll();
  } else {
    status('Задайте папку с исходниками (кнопка «…») и нажмите «Пересчитать».');
  }
}

function fillHeader() {
  const s = STATE.settings;
  $('inpCurrent').value = s.current_folder || '';
  $('inpCurrent').title = s.current_folder || '';
  $('inpYearly').value = s.yearly_folder || '';
  $('inpYearly').title = s.yearly_folder || '';
  $('inpMonth').value = s.month || 11;
  $('inpYear').value = s.year || 2026;
  const sel = $('selProfile');
  sel.innerHTML = '';
  for (const p of STATE.profiles || []) {
    const o = document.createElement('option');
    o.value = p['имя'];
    o.textContent = p['база'] && p['база'] !== '-'
      ? `${p['имя']} (база: ${p['база']})` : p['имя'];
    sel.appendChild(o);
  }
  if (STATE.profile && [...sel.options].some(o => o.value === STATE.profile))
    sel.value = STATE.profile;
  const annual = $('selYearlyProfile');
  annual.replaceChildren(...Array.from(sel.options, o => o.cloneNode(true)));
  annual.value = s.yearly_profile || STATE.profile;
  if (STATE.profile_error) status('Ошибка профиля: ' + STATE.profile_error, true);
}

/* ================= пересчёт ================= */

async function recalcAll() {
  status('Считаю отчёты…');
  $('btnRecalc').disabled = true;
  const r = await post('/api/recalc');
  $('btnRecalc').disabled = false;
  CUR_CELL = null;
  CUR_HIGHLIGHTS = [];
  showView('report');
  for (const id of ['graph', 'cellHead', 'nodeDetails']) $(id).replaceChildren();
  if (r.error) {
    GRIDS = {};
    renderTabs();
    renderReport(CUR_REPORT);
    status(r.error, true);
    toast(r.error, true);
    return;
  }
  GRIDS = r.grids || {};
  if (!CUR_REPORT || !GRIDS[CUR_REPORT])
    CUR_REPORT = STATE.settings.report in GRIDS
      ? STATE.settings.report : (Object.keys(GRIDS)[0] || null);
  renderTabs();
  if (CUR_REPORT) renderReport(CUR_REPORT);
  const errs = Object.entries(GRIDS).filter(([, g]) => g.error);
  const warnings = Object.values(GRIDS).flatMap(g => g.warnings || []);
  status(errs.length
    ? `Готово с ошибками: ${errs.map(([k]) => k).join(', ')} — ${errs[0][1].error}`
    : warnings.length ? warnings[0] : `Готово: ${Object.keys(GRIDS).length} отчётов, профиль «${r.profile}»`,
    errs.length > 0 || warnings.length > 0);
  STATE = await api('/api/state');
  fillHeader();
}

function renderTabs() {
  const tabs = $('tabs');
  tabs.innerHTML = '';
  for (const rep of STATE.reports || []) {
    const g = GRIDS[rep.key];
    const d = document.createElement('div');
    d.className = 'tab' + (rep.key === CUR_REPORT ? ' active' : '')
      + (g && g.error ? ' err' : '');
    d.textContent = rep['название'] || rep.key;
    d.onclick = () => selectReport(rep.key);
    tabs.appendChild(d);
  }
}

function selectReport(key) {
  CUR_REPORT = key;
  CUR_CELL = null;
  CUR_HIGHLIGHTS = [];
  showView('report');
  for (const id of ['graph', 'cellHead', 'nodeDetails']) $(id).replaceChildren();
  renderTabs();
  renderReport(key);
  post('/api/settings', { report: key });
}

/* ================= сетки отчётов ================= */

function renderReport(key) {
  const g = GRIDS[key];
  const box = $('report');
  box.innerHTML = '';
  $('reportTitle').textContent = '';
  $('reportMeta').innerHTML = '';
  if (!g) { $('reportHint').style.display = ''; return; }
  $('reportHint').style.display = 'none';
  if (g.error) {
    box.innerHTML = `<div class="badge-err">${esc(g.error)}</div>`;
    return;
  }
  const rep = (STATE.reports || []).find(r => r.key === key) || {};
  $('reportTitle').textContent = g.grid && g.grid.title || rep['название'] || key;
  if (g.type === 'таблица') renderTable(g.grid, box);
  else if (g.type === 'свод') renderPivot(g.grid, box);
  else if (g.type === 'шаблон') renderZab(g.grid, box);
  const skip = g.skipped_total ? `, пропущено файлов: ${g.skipped_total}` : '';
  $('reportMeta').innerHTML =
    `файл: <b>${esc(g.file || '—')}</b>${skip} — ` +
    `<a href="javascript:void(0)" id="lnkOpenFolder">папка отчётов</a>`;
  if (g.warnings && g.warnings.length) {
    const warnings = document.createElement('details');
    const summary = document.createElement('summary');
    summary.textContent = 'Предупреждения (' + g.warnings.length + ')';
    warnings.appendChild(summary);
    g.warnings.forEach(w => warnings.appendChild(Object.assign(document.createElement('div'), { textContent: w })));
    $('reportMeta').appendChild(warnings);
  }
  $('lnkOpenFolder').onclick = () => post('/api/open', {});
}

function cellTD(cls) {
  const td = document.createElement('td');
  td.className = cls;
  return td;
}

function bindCell(td, params) {
  td.classList.add('clickable');
  td.title = 'Кликните — откроется исходник МО с подсветкой, откуда берутся данные';
  td._params = { key: CUR_REPORT, ...params };
  td.onclick = () => {
    document.querySelectorAll('#report td.selected').forEach(
      x => x.classList.remove('selected'));
    td.classList.add('selected');
    selectCell(td._params, true);
  };
}

function renderTable(grid, box) {
  const t = document.createElement('table');
  const trh = document.createElement('tr');
  grid.headers.forEach((h, j) => {
    const th = document.createElement('th');
    if (j === 0) {          // первая колонка — просто «МО», без уточнения:
      th.textContent = 'МО';// правка применяется ко всем МО сразу
      th.title = h;
      th.className = 'mo-h';
    } else th.textContent = h;
    trh.appendChild(th);
  });
  t.appendChild(trh);
  grid.rows.forEach((row, i) => {
    const tr = document.createElement('tr');
    row.cells.forEach((c, j) => {
      const isName = j === 0;
      const td = cellTD(isName ? 'l' : 'num');
      td.textContent = isName ? c.v : (c.v ?? '');
      if (!isName && (c.v === 0 || c.v === '0')) td.classList.add('zero');
      bindCell(td, { row: i, col: j });
      tr.appendChild(td);
    });
    t.appendChild(tr);
  });
  box.appendChild(t);
}

function renderPivot(grid, box) {
  const t = document.createElement('table');
  const trh = document.createElement('tr');
  trh.appendChild(Object.assign(document.createElement('th'),
    { textContent: 'МО', rowSpan: 2, title: 'правка применяется ко всем МО' }));
  for (const l of grid['локализации']) {
    const th = document.createElement('th');
    th.colSpan = 3;
    th.textContent = l;
    trh.appendChild(th);
  }
  t.appendChild(trh);
  const trh2 = document.createElement('tr');
  for (const l of grid['локализации'])
    for (const label of grid.headers) {
      trh2.appendChild(Object.assign(document.createElement('th'),
        { textContent: label }));
    }
  t.appendChild(trh2);
  for (const d of grid['районы']) {
    const tr = document.createElement('tr');
    const td = cellTD('l');
    td.textContent = d;
    bindCell(td, { 'район': d, 'локализация': grid['локализации'][0], 'мера': 'м1' });
    tr.appendChild(td);
    for (const l of grid['локализации']) {
      const v = (grid.values[d] || {})[l] || [null, null, null];
      v.forEach((x, i) => {
        const td = cellTD('num' + (i === 1 ? ' iv' : ''));
        td.textContent = x ?? '';
        bindCell(td, { 'район': d, 'локализация': l, 'мера': grid.sub[i] });
        tr.appendChild(td);
      });
    }
    t.appendChild(tr);
  }
  box.appendChild(t);
}

const ZAB_SUBS = {
  'план_год': 'План (год)', 'план_мес': 'План N мес', 'факт': 'Факт',
  'проц': '% вып', 'IV': 'IV', 'зап': '% зап'
};

function renderZab(grid, box) {
  const t = document.createElement('table');
  const trh = document.createElement('tr');
  trh.appendChild(Object.assign(document.createElement('th'),
    { textContent: 'МО', rowSpan: 2, title: 'правка применяется ко всем МО' }));
  for (const l of grid['локализации']) {
    const th = document.createElement('th');
    th.colSpan = l['колонок'];
    th.textContent = l['имя'];
    trh.appendChild(th);
  }
  t.appendChild(trh);
  const trh2 = document.createElement('tr');
  for (const l of grid['локализации']) {
    const subs = l['колонок'] === 6
      ? ['план_год', 'план_мес', 'факт', 'проц', 'IV', 'зап']
      : ['план_год', 'факт', 'проц', 'IV', 'зап'];
    for (const s of subs)
      trh2.appendChild(Object.assign(document.createElement('th'),
        { textContent: ZAB_SUBS[s], className: 'subhdr' }));
  }
  t.appendChild(trh2);
  grid.rows.forEach((row, i) => {
    const tr = document.createElement('tr');
    if (row['тип'] === 'группа') {
      tr.className = 'grouphdr';
      const td = cellTD('l');
      td.colSpan = 10;
      td.textContent = row['имя'];
      tr.appendChild(td);
      t.appendChild(tr);
      return;
    }
    const td = cellTD('l rowhead');
    td.textContent = row['имя'];
    bindCell(td, { row: i, loc: grid['локализации'][0]['имя'], sub: 'факт' });
    tr.appendChild(td);
    for (const c of row['клетки'] || []) {
      const cls = c.sub.startsWith('план') ? 'num plan'
        : (c.sub === 'IV' ? 'num iv' : 'num');
      const td2 = cellTD(cls);
      td2.textContent = c.v ?? '';
      bindCell(td2, { row: i, loc: c.loc, sub: c.sub });
      tr.appendChild(td2);
    }
    t.appendChild(tr);
  });
  box.appendChild(t);
}

/* ================= выбор ячейки: сразу исходник ================= */

async function selectCell(params, jump) {
  const q = new URLSearchParams();
  q.set('key', params.key);
  for (const k of ['row', 'col', 'район', 'локализация', 'loc', 'sub', 'мера'])
    if (params[k] !== undefined) q.set(k, params[k]);
  const grid = GRIDS[params.key];
  const r = await api('/api/lineage?' + q.toString());
  if (CUR_REPORT !== params.key || grid !== GRIDS[params.key]) return;
  if (r.error) {
    $('cellHead').innerHTML = `<span class="badge-err">${esc(r.error)}</span>`;
    $('graph').innerHTML = '';
    $('nodeDetails').innerHTML = '';
    return;
  }
  const tree = r.tree;
  CUR_CELL = { ...params, label: tree.label, value: tree.value };
  CUR_HIGHLIGHTS = r.highlights || [];

  // подсветка ячейки в таблице отчёта
  document.querySelectorAll('#report td.selected').forEach(
    x => x.classList.remove('selected'));

  renderLineagePanel(tree);
  if (jump) {
    await openSourceView();
  } else {
    markSelectedCell(params);
  }
}

function markSelectedCell(params) {
  const tds = document.querySelectorAll('#report td.clickable');
  for (const td of tds) {
    const p = td._params;
    if (!p) continue;
    const same = Object.keys(p).every(k => String(p[k]) === String(params[k]));
    if (same) { td.classList.add('selected'); break; }
  }
}

function renderLineagePanel(tree) {
  window._lastTree = tree;
  const val = tree.value;
  const edits = new Map();
  for (const h of CUR_HIGHLIGHTS) {
    const period = h.period || 'current';
    edits.set([period, h.source, h.field].join('|'), h);
  }
  const chips = [...edits.values()].map(h =>
    '<button class="primary btn-edit" data-mask="' + esc(h.source) +
    '" data-period="' + esc(h.period || 'current') + '" data-field="' + esc(h.field || '') +
    '">' + (h.period === 'yearly' ? 'Годовые' : 'Текущие') +
    ' · ' + esc(h.field || h.source) + '</button>').join('');

  $('cellHead').innerHTML =
    `<b>${esc(tree.label)}</b>` +
    (val !== null && val !== undefined ? ` = <b>${esc(fmtNum(val))}</b>` : '') +
    (chips ? `<div class="chips">${chips}</div>` : '');
  for (const b of $('cellHead').querySelectorAll('.btn-edit')) {
    b.onclick = () => openSourceView(b.dataset.mask, b.dataset.field, b.dataset.period);
  }

  renderGraph($('graph'), tree, showNode);
  renderLegend($('legend'));
  showNode(tree);
}

function showNode(n) {
  const d = $('nodeDetails');
  const k = (KINDS[n.kind] || {}).n || n.kind;
  let html = `<div class="pill"><b>${esc(k)}</b> ${esc(n.label)}</div>`;
  if (n.value !== null && n.value !== undefined && n.value !== '')
    html += `<div>значение: <b>${esc(n.value)}</b></div>`;
  const det = Object.entries(n.details || {});
  if (det.length) {
    html += '<table>';
    for (const [kk, vv] of det)
      html += `<tr><td class="k">${esc(kk)}</td><td>${esc(vv)}</td></tr>`;
    html += '</table>';
  }
  if (n.edit && n.edit.source) {
    html += `<button class="primary btn-edit" data-mask="${esc(n.edit.source)}"
      data-field="${esc(n.edit.field || '')}">Править «${esc(n.edit.source)}»</button>`;
    const b = html;
    d.innerHTML = b;
    const btn = d.querySelector('.btn-edit');
    if (btn) btn.onclick = () => openSourceView(btn.dataset.mask, btn.dataset.field, n.edit.period);
    return;
  }
  d.innerHTML = html;
}

/* ================= исходник МО ================= */

function showView(which) {
  $('viewReport').classList.toggle('hidden', which !== 'report');
  $('viewSource').classList.toggle('hidden', which !== 'source');
  if (which === 'report' && CUR_CELL) markSelectedCell(CUR_CELL);
}

function setStep(n) {
  for (let i = 1; i <= 3; i++)
    $('st' + i).classList.toggle('on', i <= n);
}

function describeMask(m) {
  const parts = [];
  if (m['лист']) parts.push(`лист «${esc(m['лист'])}»`);
  const loc = m['строка'];
  if (loc && loc['тип'] === 'по_полям')
    parts.push(`строка по колонкам ${(loc['колонки'] || []).map(colLetter).join(',')} = [${(loc['значения'] || []).map(v => `«${esc(v)}»`).join(', ')}]`);
  if (loc && loc['тип'] === 'якорь_строк')
    parts.push(`строка по якорю «${esc((loc['значения'] || [])[0])}» + смещение`);
  if (m['режим']) parts.push(`режим: ${esc(m['режим'])}`);
  const cols = Object.entries(m['колонки'] || {})
    .map(([k, v]) => `«${esc(k)}» из колонки ${colLetter(typeof v === 'object' ? v['колонка'] : v)}`).join(', ');
  if (cols) parts.push(`значения: ${cols}`);
  return parts.join('; ') || '—';
}

/* Открыть исходник МО: маска + (опц.) поле, или всё для текущей ячейки. */
async function openSourceView(maskName, fieldName, requestedPeriod) {
  if (!STATE) return;
  const selected = CUR_CELL;
  let mask = maskName, field = fieldName || null;

  // откуда данные сейчас — по последним highlights выбранной ячейки
  let hi = [];
  if (mask) {
    hi = CUR_HIGHLIGHTS.filter(h => h.source === mask &&
      (!requestedPeriod || h.period === requestedPeriod) && (!field || h.field === field));
    if (field == null && hi.length) field = hi[0].field || null;
  } else if (CUR_HIGHLIGHTS.length) {
    hi = CUR_HIGHLIGHTS;
    mask = hi[0].source;
    if (field == null) field = hi[0].field || null;
  }
  if (!mask) {
    toast('Эта ячейка не читается из исходников МО (расчёт или константа)', true);
    return;
  }

  const period = requestedPeriod || hi[0]?.period || 'current';
  const edition = period === 'yearly' ? STATE.settings.yearly_profile : STATE.profile;
  hi = hi.filter(h => (h.period || 'current') === period);
  const mc = await api('/api/mask?period=' + period + '&name=' + encodeURIComponent(mask));
  if (!mc.mask) { toast(mc.error || 'маска не найдена', true); return; }
  const maskCfg = mc.mask;
  const fields = Object.keys(maskCfg['колонки'] || {});
  if (field && !fields.includes(field)) field = null;
  if (!field && fields.length) field = fields[0];

  const files = await api('/api/files');
  if (CUR_CELL !== selected) return;
  if (files.error) { toast(files.error, true); return; }
  const allFiles = (period === 'yearly' ? files.yearly : files.files) || [];
  if (!allFiles.length) { toast('В папке исходников нет файлов', true); return; }

  // файл МО для примера: из подсветки (файл этого МО), иначе запомненный
  let file = null;
  const hiFile = hi.find(h => h.cell && allFiles.includes(h.cell.file));
  if (hiFile) file = hiFile.cell.file;
  else if (hi.some(h => h.cell && h.cell.file)) {
    toast('Файл МО не найден в выбранной папке. Пересчитайте отчёты.', true);
    return;
  } else {
    const remembered = localStorage.getItem('emu.file');
    if (remembered && allFiles.includes(remembered)) file = remembered;
  }
  if (!file) file = allFiles[0];

  SRC = { mask, field, maskCfg, files, file, sheet: null, grid: null, period, edition };

  // заголовок вида
  $('srcCellTitle').innerHTML = CUR_CELL
    ? `ячейка отчёта: <b>${esc(CUR_CELL.label)}</b>` +
      (CUR_CELL.value != null ? ` = <b>${esc(fmtNum(CUR_CELL.value))}</b>` : '')
    : `правка привязки «${esc(mask)}»`;

  // «откуда сейчас»: карточки по каждой маске
  $('srcCellTitle').prepend((period === 'yearly' ? 'Годовые' : 'Текущие') + ' · ' + edition + ' · ');
  const box = $('originBox');
  box.innerHTML = '';
  const perMask = {};
  for (const h of (mask ? hi : CUR_HIGHLIGHTS)) {
    (perMask[h.source] = perMask[h.source] || []).push(h);
  }
  const sources = Object.keys(perMask).length ? Object.keys(perMask)
    : (mask ? [mask] : []);
  for (const srcName of sources) {
    const hh = perMask[srcName] || [];
    const mc2 = srcName === mask ? maskCfg
      : (await api('/api/mask?period=' + period + '&name=' + encodeURIComponent(srcName))).mask;
    const card = document.createElement('div');
    card.className = 'origin-card';
    let place = '';
    if (hh.length) {
      const c0 = hh[0].cell || {};
      const cells = [];
      for (const h of hh) {
        if (h.cell && h.cell.row != null)
          cells.push(cellAddr(h.cell.row, h.cell.col));
        for (const c of (h.cells || []))
          cells.push(cellAddr(c.row, c.col));
      }
      const uniq = [...new Set(cells)];
      place = uniq.length
        ? ` — сейчас из ${uniq.length === 1 ? 'ячейки' : 'ячеек'} ` +
          uniq.slice(0, 8).map(a => `<b>${esc(a)}</b>`).join(', ') +
          (uniq.length > 8 ? ` и ещё ${uniq.length - 8}` : '')
          + (c0.sheet ? ` листа «${esc(c0.sheet)}»` : '')
        : '';
    }
    card.innerHTML =
      `<div class="m">«${esc(srcName)}»</div>` +
      `<div class="d">${mc2 ? describeMask(mc2) : ''}${place}</div>`;
    box.appendChild(card);
  }
  if (!sources.length)
    box.innerHTML = '<div class="origin-card"><div class="d">для этой ячейки ' +
      'нет привязок к исходникам (расчёт/константа)</div></div>';

  // поле (если у маски их несколько)
  renderFieldSelect(fields, field);

  // селекты файла/листа
  const fs = $('selFile');
  fs.innerHTML = '';
  for (const f of allFiles) fs.add(new Option(f, f));
  fs.value = file;

  $('srcProposal').innerHTML = '';
  setStep(1);
  showView('source');

  fs.onchange = async () => {
    localStorage.setItem('emu.file', fs.value);
    SRC.file = fs.value;
    SRC.sheet = null;
    await loadSheet();
  };
  await loadSheet();
}

function renderFieldSelect(fields, field) {
  const old = document.getElementById('labField');
  if (old) old.remove();
  if (!fields || fields.length < 2) return;
  const lab = document.createElement('label');
  lab.id = 'labField';
  lab.innerHTML = `Поле <select id="selField" title="какое поле берём из колонки"></select>`;
  const note = document.querySelector('#srcControls .mo-note');
  if (note) $('srcControls').insertBefore(lab, note);
  else $('srcControls').appendChild(lab);
  const sel = lab.querySelector('select');
  for (const k of fields) {
    const o = document.createElement('option');
    o.value = k; o.textContent = k;
    sel.appendChild(o);
  }
  if (field) sel.value = field;
  sel.onchange = () => { SRC.field = sel.value; paintGrid(); };
}

async function loadSheet() {
  const source = SRC;
  const fname = source.file;
  $('srcGrid').replaceChildren();
  // желаемый лист: выбранный ранее или лист маски — просим его сразу
  const want = SRC.sheet || SRC.maskCfg['лист'] || null;
  const sh = await api('/api/sheet?period=' + SRC.period + '&file=' + encodeURIComponent(fname)
    + (want ? '&sheet=' + encodeURIComponent(want) : ''));
  if (source !== SRC || fname !== SRC.file || want !== (SRC.sheet || SRC.maskCfg['лист'] || null)) return;
  if (sh.error) { $('srcGrid').innerHTML = esc(sh.error); return; }
  const ss = $('selSheet');
  ss.innerHTML = '';
  for (const s of sh.sheets) {
    const o = document.createElement('option');
    o.value = s; o.textContent = s;
    ss.appendChild(o);
  }
  SRC.sheet = sh.sheet;      // лист, который реально прочитан (want или первый)
  ss.value = SRC.sheet;
  SRC.grid = sh.grid;
  paintGrid();
}

$('selSheet').onchange = async () => {
  SRC.sheet = $('selSheet').value;
  await loadSheet();
};

function highlightSet() {
  /* ячейки для подсветки «сейчас» в текущем файле/листе:
     {row-col: true} из CUR_HIGHLIGHTS (все маски, попавшие в ячейку). */
  const set = {};
  for (const h of CUR_HIGHLIGHTS) {
    if ((h.period || 'current') !== SRC.period) continue;
    const c = h.cell || {};
    if (c.sheet && SRC.sheet && String(c.sheet) !== String(SRC.sheet)) continue;
    if (c.file && SRC.file && c.file !== SRC.file) continue;
    if (c.row != null && c.col != null) set[c.row + '-' + c.col] = true;
    for (const cc of (h.cells || [])) set[cc.row + '-' + cc.col] = true;
  }
  return set;
}

function paintGrid() {
  const g = SRC && SRC.grid;
  const div = $('srcGrid');
  if (!g || g.error) { div.innerHTML = esc((g && g.error) || 'пусто'); return; }
  const nCols = Math.max(g.total_cols || 0, 12);
  const rows0 = g.rows[0] || [];
  const nColsShow = Math.min(nCols, rows0.length || 12);
  const t = document.createElement('table');
  t.className = 'excel';

  // ширины колонок — по содержимому, чтобы даты/текст не обрезались
  const chars = g.col_chars || [];
  const trh = document.createElement('tr');
  trh.appendChild(Object.assign(document.createElement('th'),
    { className: 'corner' }));
  for (let c = 0; c < nColsShow; c++) {
    const th = document.createElement('th');
    th.textContent = colLetter(c);
    if (chars[c]) th.style.minWidth = Math.min(chars[c] * 8.6 + 16, 560) + 'px';
    trh.appendChild(th);
  }
  t.appendChild(trh);

  const now = highlightSet();

  // подсветки текущей привязки маски
  const mask = SRC.maskCfg;
  const keyCols = (mask['строка'] || {})['колонки'] || [];
  const valCols = Object.entries(mask['колонки'] || {})
    .filter(([k]) => !SRC.field || k === SRC.field || Object.keys(mask['колонки']).length === 1)
    .map(([k, v]) => ({ f: k, c: typeof v === 'object' ? v['колонка'] : v }));

  let scrolled = false;
  g.rows.forEach((row, i) => {
    const tr = document.createElement('tr');
    tr.appendChild(Object.assign(document.createElement('td'),
      { className: 'rownum', textContent: i + 1 }));
    row.forEach((v, c) => {
      const td = document.createElement('td');
      td.className = 'cellv';
      td.textContent = v;
      if (chars[c]) td.style.minWidth = Math.min(chars[c] * 8.6 + 16, 560) + 'px';
      if (keyCols.includes(c)) td.classList.add('key');
      for (const vc of valCols)
        if (vc.c === c) { td.classList.add('valcol'); td.title = 'поле «' + vc.f + '»'; }
      if (now[i + '-' + c]) {
        td.classList.add('now');
        td.title = 'отсюда берутся данные сейчас';
      }
      td.onclick = () => {
        t.querySelectorAll('td.hl').forEach(x => x.classList.remove('hl'));
        td.classList.add('hl');
        setStep(2);
        propose(i, c);
      };
      tr.appendChild(td);
    });
    t.appendChild(tr);
  });
  div.innerHTML = '';
  div.appendChild(t);
  if (g.total_rows > g.rows.length)
    div.insertAdjacentHTML('beforeend',
      `<div class="field-note">показаны первые ${g.rows.length} из ${g.total_rows} строк</div>`);

  // автопрокрутка к месту, откуда берутся данные
  const firstNow = div.querySelector('td.now');
  if (firstNow) {
    setTimeout(() => firstNow.scrollIntoView(
      { block: 'center', inline: 'center' }), 60);
  }
}

/* ================= предложение правки и применение ================= */

async function propose(rowIdx, colIdx) {
  const p = $('srcProposal');
  p.innerHTML = '<div class="field-note">думаю…</div>';
  const r = await post('/api/bind/propose', {
    mask: SRC.mask, file: SRC.file, sheet: SRC.sheet, period: SRC.period,
    row: rowIdx, col: colIdx, field: SRC.field,
  });
  if (r.error) {
    p.innerHTML = `<div class="badge-err">${esc(r.error)}</div>`;
    return;
  }
  const titles = {
    'строка': 'Строка данных — читать эту строку',
    'колонка': `Колонка значения${SRC.field ? ` «${SRC.field}»` : ''} — брать из этой колонки`,
    'лист': 'Лист чтения — этот лист',
    'названия': 'Название — добавить в список строк',
  };
  let html = `<div class="prop-head">ячейка <b>${esc(r['адрес'])}</b>` +
    (r['примечание'] ? `, ${esc(r['примечание'])}` : '') + '</div>';
  if (!r['предложения'].length)
    html += '<div class="field-note">сюда ничего назначить нельзя</div>';
  r['предложения'].forEach((pr, idx) => {
    let trial = '';
    if (pr.trial) {
      if (pr.trial.error) trial = `<div class="badge-err">проба: ${esc(pr.trial.error)}</div>`;
      else if (pr.trial.value !== undefined)
        trial = `<div class="badge-ok">проба реальным движком: значение = <b>${esc(pr.trial.value)}</b></div>`;
      else if (pr.trial['найдена_строка'] !== undefined)
        trial = `<div class="badge-ok">проба: строка найдётся (№ ${pr.trial['найдена_строка']})</div>`;
      else
        trial = `<div class="badge-ok">проба: ок</div>`;
    }
    html += `<div class="prop-card">
      <div class="prop-title">${esc(titles[pr.kind] || pr.kind)}</div>
      <div class="prop-desc">${esc(pr.desc)}</div>
      ${trial}
      <button class="primary" data-i="${idx}">Применить ко всем МО</button>
    </div>`;
  });
  p.innerHTML = html;
  p.querySelectorAll('button.primary').forEach(b => {
    b.onclick = () => {
      const pr = r['предложения'][+b.dataset.i];
      applyPatch(pr['patch_full']);
    };
  });
}

async function applyPatch(patch) {
  const cur = (STATE.profiles || []).find(p => p['имя'] === SRC.edition);
  const isInherited = cur && cur['база'] && cur['база'] !== '-';
  let profile = SRC.edition;
  let created = null;
  if (!isInherited || profile === 'ФСН-7' || STATE.profile === STATE.settings.yearly_profile) {
    // базовый профиль не портим: автоматически создаём файл-наследник
    const name = profile + (SRC.period === 'yearly' ? '-годовые-правки' : '-правки');
    const cr = await post('/api/profiles/create', {
      name, base: profile, period: SRC.period,
      'описание': 'правки, сделанные в эмуляторе',
    });
    if (cr.error && !String(cr.error).includes('уже существует')) {
      toast(cr.error, true);
      return;
    }
    if (!cr.error) created = name;
    profile = name;
  }
  await doApply(patch, profile, created);
}

async function doApply(patch, profile, created) {
  const rr = await post('/api/bind/apply', { patch, profile, period: SRC.period });
  if (rr.error || !rr.ok) { toast(rr.error || 'не применилось', true); return; }
  GRIDS = {};
  for (const [k, g] of Object.entries(rr.grids || {})) GRIDS[k] = g;
  STATE = await api('/api/state');
  fillHeader();
  renderTabs();
  renderReport(CUR_REPORT);
  showView('report');
  setStep(3);
  const errs = Object.entries(GRIDS).filter(([, g]) => g.error);
  const warnings = Object.values(GRIDS).flatMap(g => g.warnings || []);
  status(errs.length
    ? `Пересчитано с ошибками: ${errs.map(([k]) => k).join(', ')} — ${errs[0][1].error}`
    : warnings.length ? warnings[0] : `Пересчитано: ${Object.keys(GRIDS).length} отчётов, профиль «${profile}»`,
    errs.length > 0 || warnings.length > 0);
  if (CUR_CELL) await selectCell(CUR_CELL, false);
  toast(created
    ? `Создан профиль «${created}»: правка сохранена в файл и применена ко всем МО`
    : `Правка сохранена в профиль «${profile}» и применена ко всем МО`);
  setStep(1);
}

$('btnBack').onclick = () => showView('report');

/* ================= профиль: дельта, откат ================= */

async function dlgNewProfile() {
  $('modalTitle').textContent = 'Новый профиль (наследник)';
  $('modalBody').innerHTML = `
    <div class="fm">
      <label>Имя профиля
        <input id="npName" placeholder="например, Ф7-2027-правки">
      </label>
      <label>Наследует
        <select id="npBase"></select>
      </label>
      <label>Описание
        <input id="npDesc" placeholder="что изменено">
      </label>
    </div>`;
  $('modalActions').innerHTML = `
    <button class="primary" id="npOk">Создать</button>
    <button class="ghost" id="npCancel">Отмена</button>`;
  const sel = $('npBase');
  for (const p of STATE.profiles || []) {
    const o = document.createElement('option');
    o.value = p['имя']; o.textContent = p['имя'];
    sel.appendChild(o);
  }
  if (STATE.profile) sel.value = STATE.profile;
  $('modal').classList.remove('hidden');
  $('npCancel').onclick = () => $('modal').classList.add('hidden');
  $('npOk').onclick = async () => {
    const r = await post('/api/profiles/create', {
      name: $('npName').value.trim(),
      base: sel.value,
      'описание': $('npDesc').value.trim(),
    });
    if (r.error) { toast(r.error, true); return; }
    $('modal').classList.add('hidden');
    toast('Профиль создан: ' + r.profile);
    STATE = await api('/api/state');
    fillHeader();
    await recalcAll();
  };
}

async function dlgDelta() {
  const r = await api('/api/profiles/delta?name=' +
    encodeURIComponent(STATE.profile));
  if (r.error) { toast(r.error, true); return; }
  $('modalTitle').textContent = 'Дельта профиля «' + STATE.profile + '»';
  $('modalBody').innerHTML =
    `<div class="field-note">Это файл profiles/${esc(STATE.profile)}.json —
    только отличия от базы. Именно его увидит движок вместе с базой.</div>
    <pre class="delta-pre">${esc(JSON.stringify(r.delta, null, 2))}</pre>`;
  $('modalActions').innerHTML =
    '<button class="ghost" id="dClose">Закрыть</button>';
  $('modal').classList.remove('hidden');
  $('dClose').onclick = () => $('modal').classList.add('hidden');
}

async function doUndo() {
  $('modalTitle').textContent = 'Откат последней правки';
  $('modalBody').innerHTML =
    `<div>Откатить последнюю правку профиля «${esc(STATE.profile)}»?</div>`;
  $('modalActions').innerHTML = `
    <button class="danger" id="unYes">Откатить</button>
    <button class="ghost" id="unNo">Отмена</button>`;
  $('modal').classList.remove('hidden');
  $('unNo').onclick = () => $('modal').classList.add('hidden');
  $('unYes').onclick = async () => {
    $('modal').classList.add('hidden');
    const r = await post('/api/profiles/undo', { name: STATE.profile });
    if (r.error) { toast(r.error, true); return; }
    GRIDS = {};
    for (const [k, g] of Object.entries(r.grids || {})) GRIDS[k] = g;
    renderTabs();
    renderReport(CUR_REPORT);
    showView('report');
    STATE = await api('/api/state');
    fillHeader();
    if (CUR_CELL) await selectCell(CUR_CELL, false);
    toast('Откат выполнен');
  };
}

/* ================= выбор папки ================= */

async function dlgFolder(which) {
  let path = '';
  $('modalTitle').textContent = which === 'current'
    ? 'Папка текущих исходников' : 'Папка годовых исходников';
  $('modalBody').innerHTML = `<div class="browse-list" id="bl"></div>`;
  $('modalActions').innerHTML = `
    <input id="bpManual" placeholder="или вставьте путь вручную" style="flex:1;padding:7px 9px;border:1px solid #d8dee6;border-radius:4px">
    <button class="primary" id="bpOk">Выбрать</button>
    <button class="ghost" id="bpCancel">Отмена</button>`;
  $('modal').classList.remove('hidden');
  let chosen = '';
  async function load(p) {
    const r = await api('/api/browse?path=' + encodeURIComponent(p));
    const bl = $('bl');
    if (r.error) { bl.innerHTML = esc(r.error); return; }
    chosen = r.path || '';
    bl.innerHTML = '';
    if (r.parent !== null && r.parent !== undefined && r.parent !== '') {
      const d = document.createElement('div');
      d.textContent = '… (вверх)';
      d.onclick = () => load(r.parent);
      bl.appendChild(d);
    }
    for (const dir of (r.dirs || [])) {
      const d = document.createElement('div');
      d.textContent = '📁 ' + dir;
      d.onclick = () => load(chosen ? chosen + (chosen.endsWith('/') || chosen.endsWith('\\') ? '' : '/') + dir : dir);
      bl.appendChild(d);
    }
  }
  await load('');
  $('bpCancel').onclick = () => $('modal').classList.add('hidden');
  $('bpOk').onclick = async () => {
    const p = $('bpManual').value.trim() || chosen;
    if (!p) return;
    $('modal').classList.add('hidden');
    const field = which === 'current' ? 'current_folder' : 'yearly_folder';
    await post('/api/settings', { [field]: p });
    STATE = await api('/api/state');
    fillHeader();
    await recalcAll();
  };
}

/* ================= шапка: события ================= */

$('btnRecalc').onclick = async () => {
  await post('/api/settings', {
    month: parseInt($('inpMonth').value, 10),
    year: parseInt($('inpYear').value, 10),
  });
  await recalcAll();
};
$('selProfile').onchange = async () => {
  await post('/api/settings', { profile: $('selProfile').value });
  STATE = await api('/api/state');
  await recalcAll();
};
$('selYearlyProfile').onchange = async () => {
  await post('/api/settings', { yearly_profile: $('selYearlyProfile').value });
  STATE = await api('/api/state');
  await recalcAll();
};
$('btnNewProfile').onclick = dlgNewProfile;
$('btnDelta').onclick = dlgDelta;
$('btnUndo').onclick = doUndo;
$('btnGraphZoom').onclick = toggleGraphMode;
$('btnPickCurrent').onclick = () => dlgFolder('current');
$('btnPickYearly').onclick = () => dlgFolder('yearly');
$('btnFolder').onclick = () => post('/api/open', {});
$('btnExit').onclick = async () => {
  await post('/api/shutdown');
  document.body.innerHTML = '<div style="padding:40px;font:16px sans-serif">Эмулятор остановлен. Окно можно закрыть.</div>';
};

init();
