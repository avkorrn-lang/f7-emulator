/* Граф происхождения ячейки: дерево -> SVG (без внешних библиотек).
   Режимы: «вписать» (весь граф виден) и «1:1» (реальный размер + прокрутка). */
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

const NW = 178, NH = 46, GX = 34, GY = 10, PAD = 12;
let G_MODE = 'fit';      // 'fit' | '1:1'
let G_SIZE = { W: 0, H: 0 };

function renderGraph(svg, tree, onNode) {
  if (!tree) { svg.innerHTML = ''; return; }

  // размеры поддеревьев
  let idSeq = 0;
  (function walk(n) {
    n._id = 'n' + (idSeq++);
    n._h = Math.max(NH, (n.children || []).reduce(
      (s, c) => s + walk(c), 0) + GY * Math.max(0, (n.children || []).length - 1));
    return n._h;
  })(tree);

  const positions = [];
  let maxDepth = 0;

  function layout(n, depth, top) {
    const kids = n.children || [];
    const kidsH = kids.reduce((s, c) => s + c._h, 0) + GY * (kids.length - 1);
    let y = top + (n._h - Math.max(NH, kidsH)) / 2;
    const x = PAD + depth * (NW + GX);
    n._x = x; n._y = y;
    maxDepth = Math.max(maxDepth, depth);
    positions.push(n);
    let cy = top;
    for (const c of kids) {
      layout(c, depth + 1, cy);
      cy += c._h + GY;
    }
  }
  layout(tree, 0, 0);

  const W = PAD * 2 + (maxDepth + 1) * NW + maxDepth * GX;
  const H = tree._h + PAD * 2;
  G_SIZE = { W, H };

  svg.setAttribute('viewBox', `0 0 ${W} ${H}`);
  svg.innerHTML = '';

  const NS = 'http://www.w3.org/2000/svg';
  const edges = document.createElementNS(NS, 'g');
  const nodes = document.createElementNS(NS, 'g');
  svg.appendChild(edges); svg.appendChild(nodes);

  function draw(n) {
    for (const c of (n.children || [])) {
      const p = document.createElementNS(NS, 'path');
      const x1 = n._x + NW, y1 = n._y + NH / 2;
      const x2 = c._x, y2 = c._y + NH / 2;
      const mx = (x1 + x2) / 2;
      p.setAttribute('d', `M ${x1} ${y1} C ${mx} ${y1}, ${mx} ${y2}, ${x2} ${y2}`);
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
    rect.setAttribute('rx', 6);
    rect.setAttribute('fill', n.status === 'err' ? '#fee2e2' : k.c);
    rect.setAttribute('stroke', n.status === 'err' ? '#dc2626' : k.b);
    rect.setAttribute('stroke-width', n.status === 'warn' ? '2.2' : '1.2');
    if (n.status === 'warn') rect.setAttribute('stroke-dasharray', '5 3');
    g.appendChild(rect);

    const t1 = document.createElementNS(NS, 'text');
    t1.setAttribute('class', 'lbl');
    t1.setAttribute('x', 8); t1.setAttribute('y', 18);
    let lbl = n.label || '';
    if (lbl.length > 26) lbl = lbl.slice(0, 25) + '…';
    t1.textContent = lbl;
    g.appendChild(t1);

    const t2 = document.createElementNS(NS, 'text');
    t2.setAttribute('class', 'val');
    t2.setAttribute('x', 8); t2.setAttribute('y', 38);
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
    const scale = Math.min(1, w / G_SIZE.W);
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
