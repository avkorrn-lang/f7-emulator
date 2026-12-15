'use strict';
/* Эмулятор Ф7: логика интерфейса. */

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g,
  c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmtNum = v => (typeof v === 'number' ? (Math.round(v * 100) / 100).toLocaleString('ru-RU') : v);

let STATE = null;      // /api/state
let GRIDS = {};        // key -> {grid, error, ...}
let CUR_REPORT = null;
let CUR_CELL = null;   // params текущей выбранной ячейки
let LAST_TREE = null;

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
  toast._t = setTimeout(() => t.classList.add('hidden'), 3800);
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
  const rep = STATE.settings.report;
  if (rep && GRIDS[rep]) selectReport(rep);
}

function fillHeader() {
  const s = STATE.settings;
  $('inpCurrent').value = s.current_folder || '';
  $('inpYearly').value = s.yearly_folder || '';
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
  if (STATE.profile_error) status('Ошибка профиля: ' + STATE.profile_error, true);
}

/* ================= пересчёт ================= */

async function recalcAll() {
  status('Считаю отчёты…');
  $('btnRecalc').disabled = true;
  const r = await post('/api/recalc');
  $('btnRecalc').disabled = false;
  if (r.error) { status(r.error, true); toast(r.error, true); return; }
  GRIDS = r.grids || {};
  renderTabs();
  if (!CUR_REPORT || !GRIDS[CUR_REPORT])
    CUR_REPORT = STATE.settings.report in GRIDS
      ? STATE.settings.report : (Object.keys(GRIDS)[0] || null);
  if (CUR_REPORT) renderReport(CUR_REPORT);
  const errs = Object.entries(GRIDS).filter(([, g]) => g.error);
  status(errs.length
    ? `Готово с ошибками: ${errs.map(([k]) => k).join(', ')} — ${errs[0][1].error}`
    : `Готово: ${Object.keys(GRIDS).length} отчётов, профиль «${r.profile}»`,
    errs.length > 0);
  // обновить delta-кнопку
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
  if (CUR_CELL && CUR_CELL.key === key) highlightCell();
  const skip = g.skipped_total ? `, пропущено файлов: ${g.skipped_total}` : '';
  $('reportMeta').innerHTML =
    `файл: <b>${esc(g.file || '—')}</b>${skip} — ` +
    `<a href="javascript:void(0)" id="lnkOpenFolder">папка отчётов</a>`;
  $('lnkOpenFolder').onclick = () => post('/api/open', {});
}

function cellTD(cls) {
  const td = document.createElement('td');
  td.className = cls;
  return td;
}

function bindCell(td, params) {
  td.classList.add('clickable');
  td.onclick = () => {
    document.querySelectorAll('#report td.selected').forEach(
      x => x.classList.remove('selected'));
    td.classList.add('selected');
    showLineage({ key: CUR_REPORT, ...params });
  };
}

function renderTable(grid, box) {
  const t = document.createElement('table');
  const trh = document.createElement('tr');
  for (const h of grid.headers) {
    const th = document.createElement('th');
    th.textContent = h;
    trh.appendChild(th);
  }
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
    { textContent: 'Район', rowSpan: 2 }));
  for (const l of grid['локализации']) {
    const th = document.createElement('th');
    th.colSpan = 3;
    th.textContent = l;
    trh.appendChild(th);
  }
  t.appendChild(trh);
  const trh2 = document.createElement('tr');
  for (const l of grid['локализации'])
    for (const s of grid.sub) {
      trh2.appendChild(Object.assign(document.createElement('th'),
        { textContent: s === 'м1' ? 'числ.' : (s === 'м2' ? 'IV' : '%') }));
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
    { textContent: 'МО', rowSpan: 2 }));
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

function highlightCell() {
  // подсветка последней выбранной ячейки после перерисовки
  if (!CUR_CELL) return;
  const { key } = CUR_CELL;
  if (key !== CUR_REPORT) return;
  // для простоты: не восстанавливаем точную ячейку после перерисовки
}

/* ================= происхождение ================= */

async function showLineage(params) {
  CUR_CELL = params;
  const q = new URLSearchParams();
  q.set('key', params.key);
  for (const k of ['row', 'col', 'район', 'локализация', 'loc', 'sub', 'мера'])
    if (params[k] !== undefined) q.set(k, params[k]);
  const r = await api('/api/lineage?' + q.toString());
  if (r.error) {
    $('cellHead').innerHTML = `<span class="badge-err">${esc(r.error)}</span>`;
    $('graph').innerHTML = '';
    $('nodeDetails').innerHTML = '';
    return;
  }
  LAST_TREE = r.tree;
  window._lastTree = r.tree;
  const val = r.tree.value;
  $('cellHead').innerHTML =
    `<b>${esc(r.tree.label)}</b>` +
    (val !== null && val !== undefined ? ` = <b>${esc(val)}</b>` : '');
  renderGraph($('graph'), r.tree, showNode);
  renderLegend($('legend'));
  showNode(r.tree);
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
    html += `<button class="primary btn-edit" onclick="openBinding('${esc(n.edit.source)}')">Изменить привязку «${esc(n.edit.source)}»</button>`;
  }
  d.innerHTML = html;
}
window.openBinding = openBinding;

/* ================= редактор привязок ================= */

async function openBinding(maskName) {
  if (!maskName || !STATE) return;
  // контекст маски из сервера
  const files = await api('/api/files');
  if (files.error) { toast(files.error, true); return; }
  const mc = await api('/api/mask?name=' + encodeURIComponent(maskName));
  if (!mc.mask) { toast(mc.error || 'маска не найдена', true); return; }
  const mask = mc.mask;

  const title = `Привязка источника «${maskName}»`;
  const body = $('modalBody');
  const act = $('modalActions');
  $('modalTitle').textContent = title;
  body.innerHTML = `
    <div class="steps">
      <div class="step"><h4>1. Исходник</h4>
        <select id="bindFile" style="max-width:260px"></select>
        <select id="bindSheet"></select>
      </div>
      <div class="step"><h4>2. Что назначить кликом</h4>
        <div class="fm">
          <label>Действие
            <select id="bindMode">
              <option value="row">строку данных (ключи строки)</option>
              <option value="column">колонку значения поля</option>
              <option value="sheet">лист чтения</option>
              ${mask['режим'] === 'строки_по_списку' ? '<option value="names">строку в список названий</option>' : ''}
            </select>
          </label>
          <label id="bindFieldRow">поле маски
            <select id="bindField"></select>
          </label>
        </div>
      </div>
      <div class="step"><h4>Как сейчас привязано</h4>
        <div id="maskNow" style="font-size:12px;color:#66707d"></div>
      </div>
    </div>
    <div class="srcgrid"><div class="scroll" id="srcGrid">загрузка…</div></div>
    <div id="bindProposal"></div>
  `;
  act.innerHTML = '';
  $('modal').classList.remove('hidden');

  const renderMaskNow = () => {
    const m = mask;
    let s = '';
    if (m['лист']) s += `лист: <b>${esc(m['лист'])}</b>; `;
    if (m['строка']) s += `ключи: колонки ${esc(m['строка']['колонки'])} = ${esc(m['строка']['значения'])}; `;
    if (m['режим']) s += `режим: ${esc(m['режим'])}; `;
    const cols = Object.entries(m['колонки'] || {})
      .map(([k, v]) => `${esc(k)}→${esc(v)}`).join(', ');
    if (cols) s += `колонки: ${cols}`;
    $('maskNow').innerHTML = s || '—';
  };
  renderMaskNow();

  // поля маски для выбора колонки
  const fsel = $('bindField');
  fsel.innerHTML = '';
  for (const k of Object.keys(mask['колонки'] || {})) {
    const o = document.createElement('option');
    o.value = k; o.textContent = k;
    fsel.appendChild(o);
  }

  const fs = $('bindFile');
  fs.innerHTML = '';
  for (const f of files.files) {
    const o = document.createElement('option');
    o.value = f; o.textContent = f;
    fs.appendChild(o);
  }
  // предвыбор файла: если в графе был узел файла — не знаем; берём первый

  let curSheet = null;
  let curGrid = null;

  async function loadSheet() {
    const fname = fs.value;
    const sh = await api('/api/sheet?file=' + encodeURIComponent(fname)
      + (curSheet ? '&sheet=' + encodeURIComponent(curSheet) : ''));
    if (sh.error) { $('srcGrid').innerHTML = esc(sh.error); return; }
    const ss = $('bindSheet');
    ss.innerHTML = '';
    for (const s of sh.sheets) {
      const o = document.createElement('option');
      o.value = s; o.textContent = s;
      ss.appendChild(o);
    }
    if (curSheet && sh.sheets.includes(curSheet)) ss.value = curSheet;
    curSheet = sh.sheet;
    curGrid = sh.grid;
    renderSrcGrid();
  }

  function renderSrcGrid() {
    const g = curGrid;
    const modeSel = $('bindMode');
    const div = $('srcGrid');
    if (!g || g.error) { div.innerHTML = esc((g && g.error) || 'пусто'); return; }
    const t = document.createElement('table');
    const trh = document.createElement('tr');
    const th0 = document.createElement('th');
    th0.className = 'rownum';
    th0.textContent = '↓строка';
    trh.appendChild(th0);
    const L = 'ABCDEFGHIJKLMNOP';
    const mode = modeSel.value;
    const field = $('bindField').value;
    const mask2 = mask;
    const keyCols = (mask2['строка'] || {})['колонки'] || [];
    for (let c = 0; c < (g.rows[0] || []).length; c++) {
      const th = document.createElement('th');
      th.textContent = L[c] || c;
      trh.appendChild(th);
    }
    t.appendChild(trh);
    g.rows.forEach((row, i) => {
      const tr = document.createElement('tr');
      const td0 = document.createElement('td');
      td0.className = 'rownum';
      td0.textContent = i + 1;
      tr.appendChild(td0);
      row.forEach((v, c) => {
        const td = document.createElement('td');
        td.className = 'cellv';
        td.textContent = v;
        td.title = `${L[c] || c}${i + 1}`;
        if (mode === 'row' && keyCols.includes(c)) td.classList.add('key');
        tr.appendChild(td);
      });
      t.appendChild(tr);
    });
    div.innerHTML = '';
    div.appendChild(t);

    // клики
    div.querySelectorAll('td.rownum').forEach((td, i) => {
      td.onclick = () => {
        const mode = modeSel.value;
        if (mode === 'row') propose(i, null);
        else if (mode === 'names') propose(i, null);
      };
    });
    div.querySelectorAll('td.cellv').forEach(td => {
      td.onclick = () => {
        const mode = modeSel.value;
        const rIdx = Array.prototype.indexOf.call(td.parentElement.children, td) - 1;
        const cIdx = Array.prototype.indexOf.call(td.parentElement.children, td) - 1;
        if (mode === 'column') propose(null, cIdx);
        else if (mode === 'row') {
          // клик по ячейке в режиме строки: подсказываем номер строки
          propose(rIdx, null);
        }
      };
    });
  }

  async function propose(rowIdx, colIdx) {
    const mode = $('bindMode').value;
    const field = $('bindField').value;
    const req = {
      mask: maskName,
      file: fs.value,
      sheet: curSheet,
      mode,
      row: rowIdx,
      col: colIdx,
      field,
    };
    const r = await post('/api/bind/propose', req);
    const p = $('bindProposal');
    if (r.error) {
      p.innerHTML = `<div class="badge-err">${esc(r.error)}</div>`;
      return;
    }
    const pr = r.proposal;
    let html = `<div class="pill"><b>${esc(pr.target)}</b> ${esc(pr.desc)}</div>`;
    if (r.trial) {
      if (r.trial.error) html += `<div class="badge-err">проба: ${esc(r.trial.error)}</div>`;
      else {
        const tv = r.trial.value !== undefined
          ? `значение = <b>${esc(r.trial.value)}</b> (строка ${r.trial.row + 1})`
          : `строк кодов: ${r.trial.count}, примеры: ${esc(JSON.stringify(r.trial['примеры'] || []))}`;
        html += `<div class="badge-ok">проба реальным движком: ${tv}</div>`;
      }
    }
    html += `<div class="field-note">Запишется в профиль «${esc(STATE.profile)}» (дельта):</div>
      <pre class="delta-pre">${esc(JSON.stringify(r.patch, null, 2))}</pre>
      <div class="row" style="display:flex;gap:10px;margin-top:8px">
        <button class="primary" id="btnDoApply">Применить и пересчитать</button>
        <button class="ghost" id="btnNoApply">Не применять</button>
      </div>`;
    p.innerHTML = html;
    $('btnNoApply').onclick = () => { p.innerHTML = ''; };
    $('btnDoApply').onclick = async () => {
      const rr = await post('/api/bind/apply', { patch: r.patch, profile: STATE.profile });
      if (rr.error || !rr.ok) { toast(rr.error || 'не применилось', true); return; }
      GRIDS = {};
      for (const [k, g] of Object.entries(rr.grids || {})) GRIDS[k] = g;
      STATE = await api('/api/state');
      fillHeader();
      renderTabs();
      renderReport(CUR_REPORT);
      // повторно показать происхождение той же ячейки
      if (CUR_CELL) await showLineage(CUR_CELL);
      $('modal').classList.add('hidden');
      toast('Профиль обновлён, отчёты пересчитаны');
    };
  }

  fs.onchange = async () => { curSheet = null; await loadSheet(); };
  $('bindSheet').onchange = async () => {
    curSheet = $('bindSheet').value;
    if ($('bindMode').value === 'sheet') await proposeSheetNow();
    await loadSheet();
  };
  $('bindMode').onchange = () => renderSrcGrid();
  $('bindField').onchange = () => renderSrcGrid();
  $('bindFieldRow').style.display = '';

  async function proposeSheetNow() {
    const r = await post('/api/bind/propose', {
      mask: maskName, file: fs.value, sheet: curSheet, mode: 'sheet'
    });
    if (!r.error) showProposal(r);
  }
  function showProposal(r) { /* упрощённо: используем ту же панель */ }

  await loadSheet();
  closeModalHook();
}

function closeModalHook() {
  $('modal').onclick = e => {
    if (e.target === $('modal')) $('modal').classList.add('hidden');
  };
}

/* ================= профиль: создание, дельта, откат ================= */

async function dlgNewProfile() {
  $('modalTitle').textContent = 'Новый профиль (наследник)';
  $('modalBody').innerHTML = `
    <div class="fm">
      <label>Имя профиля (латиница/кириллица, без .json)
        <input id="npName" placeholder="например, Ф7-2027-зно-правки">
      </label>
      <label>Наследует
        <select id="npBase"></select>
      </label>
      <label>Описание
        <input id="npDesc" placeholder="что изменено">
      </label>
      <div class="field-note">Правки эмулятора пишутся в новый файл, база не
      меняется. Файл появится рядом с exe: profiles/&lt;имя&gt;.json</div>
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
    STATE = await api('/api/state');
    fillHeader();
    if (CUR_CELL) await showLineage(CUR_CELL);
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
    <input id="bpManual" placeholder="или вставьте путь вручную" style="flex:1;padding:6px 8px;border:1px solid #d8dee6;border-radius:4px">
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
$('btnNewProfile').onclick = dlgNewProfile;
$('btnDelta').onclick = dlgDelta;
$('btnUndo').onclick = doUndo;
$('btnPickCurrent').onclick = () => dlgFolder('current');
$('btnPickYearly').onclick = () => dlgFolder('yearly');
$('btnFolder').onclick = () => post('/api/open', {});
$('btnExit').onclick = async () => {
  await post('/api/shutdown');
  document.body.innerHTML = '<div style="padding:40px;font:16px sans-serif">Эмулятор остановлен. Окно можно закрыть.</div>';
};

init();
