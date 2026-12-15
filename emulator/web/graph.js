/* Граф происхождения ячейки: дерево -> SVG (без внешних библиотек).
   Раскладка — сверху вниз (глубина вниз, ветви по горизонтали): так
   глубокие цепочки читаются в узкой высокой панели.
   Режимы: «вписать» (весь граф виден, но не мельче 0.72) и «1:1». */
'use strict';

const KINDS = {
  'ячейка':      { c: '#fee2e2', b: '#d92d20', n: 'ячейка отчёта' },
  'расчёт':      { c: '#ede9fe', b: '#7c3aed', n: 'расчёт' },
  'поле':        { c: '#dbeafe', b: '#2563eb', n: 'поле' },
  'файл':        { c: '#ccfbf1', b: '#0d9488', n: 'файл' },
  'источник':    { c: '#fef3c7', b: '#b45309', n: 'источник (маска)' },
  'лист':        { c: '#e2e8f0', b: '#64748b', n: 'лист' },
  'строка':      { c: '#dcfce7', b: '#15803d', n: 'строка' },
  'колонка':     { c: '#ecfccb', b: '#4d7c0f', n: 'колонка' },
  'значение':    { c: '#d1fae5', b: '#047857', n: 'значение' },
  'вычислено':   { c: '#f3e8ff', b: '#9333ea', n: 'вычислено' },
  'нуль':        { c: '#fee2e2', b: '#dc2626', n: 'тихий ноль' },
  'код':         { c: '#e0f2fe', b: '#0284c7', n: 'строка кода' },
  'справочник':  { c: '#f5f3ff', b: '#6d28d9', n: 'справочник' },
  'сумма':       { c: '#ffedd5', b: '#ea580c', n: 'сумма' },
  'формула':     { c: '#fce7f3', b: '#be185d', n: 'формула' },
  'шаблон':      { c: '#fef9c3', b: '#a16207', n: 'Шаблон.xlsx' },
  'константа':   { c: '#f1f5f9', b: '#475569', n: 'константа' },
  'спец':        { c: '#fde68a', b: '#b45309', n: 'спец-строка' },
  'итог':        { c: '#fde68a', b: '#b45309', n: 'итог' },
  'район':       { c: '#e0f2fe', b: '#0369a1', n: 'район' },
  'МО':          { c: '#e0f2fe', b: '#0369a1', n: 'МО' },
  'профиль':     { c: '#f1f5f9', b: '#64748b', n: 'профиль' },
};

const NW = 250, NH = 58, GX = 26, GY = 16, PAD = 14;
let G_MODE = 'fit';      // 'fit' | '1:1'
let G_SIZE = { W: 0, H: 0 };
const G_MIN_SCALE = 0.72;  // мельче этого — лучше прокрутка, чем нечитаемо

function renderGraph(svg, tree, onNode) {
  if (!tree) { svg.innerHTML = ''; return; }

  // размеры поддеревьев: ширина и максимальная глубина
  let idSeq = 0;
  let maxDepth = 0;
  (function walk(n, d) {
    n._id = 'n' + (idSeq++);
    n._d = d;
    if (d > maxDepth) maxDepth = d;
    const kids = n.children || [];
    if (!kids.length) { n._w = NW; return NW; }
    let w = 0;
    for (const c of kids) w += walk(c, d + 1);
    n._w = Math.max(NW, w + GX * (kids.length - 1));
    return n._w;
  })(tree, 0);

  const W = tree._w + PAD * 2;
  const H = (maxDepth + 1) * (NH + GY) - GY + PAD * 2;
  G_SIZE = { W, H };

  svg.setAttribute('viewBox', `0 0 ${W} ${H}`);
  svg.innerHTML = '';

  const NS = 'http://www.w3.org/2000/svg';
  const edges = document.createElementNS(NS, 'g');
  const nodes = document.createElementNS(NS, 'g');
  svg.appendChild(edges); svg.appendChild(nodes);

  // раскладка сверху вниз: родитель над детьми, по центру их
  function place(n, xLeft, depth) {
    const kids = n.children || [];
    let cx = xLeft;
    const centers = [];
    for (const c of kids) {
      const cc = place(c, cx, depth + 1);
      centers.push(cc);
      cx += c._w + GX;
    }
    n._cx = kids.length
      ? (centers[0] + centers[centers.length - 1]) / 2
      : xLeft + NW / 2;
    n._x = n._cx - NW / 2;
    n._y = PAD + depth * (NH + GY);
    return n._cx;
  }
  place(tree, PAD, 0);

  function draw(n) {
    for (const c of (n.children || [])) {
      const p = document.createElementNS(NS, 'path');
      const x1 = n._cx, y1 = n._y + NH;
      const x2 = c._cx, y2 = c._y;
      const my = (y1 + y2) / 2;
      p.setAttribute('d',
        `M ${x1} ${y1} C ${x1} ${my}, ${x2} ${my}, ${x2} ${y2}`);
      p.setAttribute('class', 'edge');
      edges.appendChild(p);
      draw(c);
    }
    const g = document.createElementNS(NS, 'g');
    g.setAttribute('class', 'node');
    g.setAttribute('transform', `translate(${n._x}, ${n._y})`);
    const k = KINDS[n.kind] || { c: '#eef2f7', b: '#64748b' };
    const rect = document.createElementNS(NS, 'rect');
    rect.setAttribute('width', NW); rect.setAttribute('height', NH);
    rect.setAttribute('rx', 7);
    rect.setAttribute('fill', n.status === 'err' ? '#fee2e2' : k.c);
    rect.setAttribute('stroke', n.status === 'err' ? '#dc2626' : k.b);
    rect.setAttribute('stroke-width', n.status === 'warn' ? '2.2' : '1.2');
    if (n.status === 'warn') rect.setAttribute('stroke-dasharray', '5 3');
    g.appendChild(rect);

    const t1 = document.createElementNS(NS, 'text');
    t1.setAttribute('class', 'lbl');
    t1.setAttribute('x', 10); t1.setAttribute('y', 22);
    let lbl = n.label || '';
    const t1_title = document.createElementNS(NS, 'title');
    t1_title.textContent = lbl;
    if (lbl.length > 30) lbl = lbl.slice(0, 29) + '…';
    t1.textContent = lbl;
    t1.appendChild(t1_title);
    g.appendChild(t1);

    const t2 = document.createElementNS(NS, 'text');
    t2.setAttribute('class', 'val');
    t2.setAttribute('x', 10); t2.setAttribute('y', 45);
    t2.textContent = n.value !== null && n.value !== undefined && n.value !== ''
      ? '= ' + n.value : '';
    g.appendChild(t2);

    g.addEventListener('click', () => {
      svg.querySelectorAll('.node.selected rect')
        .forEach(r => r.classList.remove('selected'));
      g.classList.add('selected');
      if (onNode) onNode(n);
    });
    nodes.appendChild(g);
  }
  draw(tree);
  applyGraphMode();
}

function applyGraphMode() {
  const svg = $('graph');
  if (!svg || !G_SIZE.W) return;
  if (G_MODE === 'fit') {
    const w = ($('graphWrap').clientWidth || 500) - 4;
    const scale = Math.max(G_MIN_SCALE, Math.min(1, w / G_SIZE.W));
    svg.setAttribute('width', Math.round(G_SIZE.W * scale));
    svg.setAttribute('height', Math.round(G_SIZE.H * scale));
  } else {
    svg.setAttribute('width', G_SIZE.W);
    svg.setAttribute('height', G_SIZE.H);
  }
}

function toggleGraphMode() {
  G_MODE = G_MODE === 'fit' ? '1:1' : 'fit';
  const b = $('btnGraphZoom');
  b.textContent = G_MODE === 'fit' ? '1:1' : 'Вписать';
  b.title = G_MODE === 'fit'
    ? 'Показать граф в реальном размере (прокрутка)'
    : 'Вписать весь граф в окно';
  applyGraphMode();
}

window.addEventListener('resize', () => {
  if (G_MODE === 'fit') applyGraphMode();
});

function renderLegend(el) {
  el.innerHTML = '';
  const used = new Set();
  (function walk(n) {
    if (n && n.kind) used.add(n.kind);
    (n && n.children || []).forEach(walk);
  })(window._lastTree);
  const items = Object.keys(KINDS).filter(k => used.has(k));
  for (const k of items) {
    const v = KINDS[k];
    const s = document.createElement('span');
    s.className = 'k';
    s.innerHTML = `<span class="sw" style="background:${v.c};border:1px solid ${v.b}"></span>${v.n}`;
    el.appendChild(s);
  }
}
