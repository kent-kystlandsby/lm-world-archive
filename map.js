'use strict';
(() => {
  const M = window.WORLD_MAP;
  const $ = id => document.getElementById(id);
  const T = name => getComputedStyle(document.documentElement).getPropertyValue(name).trim();
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const norm = v => String(v).normalize('NFKC').toLowerCase().replace(/\s+/g, '');
  const num = n => n.toLocaleString('ja-JP');
  if (!M) { $('map-loading').textContent = '地図データがありません。索引を更新してください。'; return; }

  const canvas = $('map-canvas'), ctx = canvas.getContext('2d');
  const KIND = {station:'駅', building:'ビル', park:'公園・緑地', street:'通り', place:'施設', house:'個人住宅'};
  const places = M.places, byId = new Map(places.map(p => [p.id, p])), lineById = new Map(M.lines.map(l => [l.id, l]));
  const stations = places.filter(p => p.kind === 'station'), houses = places.filter(p => p.kind === 'house');
  const named = places.filter(p => !['station','house'].includes(p.kind)).sort((a, b) => b.box[2]*b.box[3] - a.box[2]*a.box[3]);
  const layers = {lines:true, stations:true, labels:true, houses:true, areas:true};
  const LAYERS = [['lines','路線'], ['stations','駅'], ['labels','建物・施設の名前'], ['houses',`個人住宅（PH） ${num(houses.length)}か所`], ['areas','道路・川・建物の色']];
  let mode = 'map', cam = {x:0, y:0, zoom:.1}, view = {w:0, h:0}, colors = {}, selected = null, activeLine = null, area = null, drag = null, pinch = null, queued = false, hovered = null;
  const pointers = new Map();
  const center = p => [p.box[0] + p.box[2]/2, p.box[1] + p.box[3]/2];
  const marker = p => p.at || center(p);
  // A station's stop on each line, ordered around the station so a closed outline joins them.
  const stopPoints = p => { const pts = Object.values(p.points || {}); if (pts.length < 3) return pts.length ? pts : [marker(p)]; const [cx, cy] = marker(p); return pts.sort((a, b) => Math.atan2(a[1] - cy, a[0] - cx) - Math.atan2(b[1] - cy, b[0] - cx)); };
  const toScreen = ([x, y]) => [(x - cam.x) * cam.zoom, (y - cam.y) * cam.zoom];
  const archive = params => './index.html#' + new URLSearchParams(params);
  const cellLink = p => './sheet.html#' + new URLSearchParams({sheet:M.sheetId, cell:p.id});
  const short = (s, n=16) => s.length > n ? s.slice(0, n - 1) + '…' : s;

  // Every place is found by its own name; buildings also by the tenants written in them.
  const index = places.filter(p => p.kind !== 'house').flatMap(p => [
    {place:p, key:norm(p.name), label:p.name, note:KIND[p.kind]},
    ...(p.tenants || []).map(t => ({place:p, key:norm(t.name), label:t.name, note:'入居先：' + p.name})),
    ...[...(p.floorGuide || []).reduce((m, f) => { f.tenants.forEach(t => m.set(t.name, [...(m.get(t.name) || []), f.label])); return m; }, new Map())].map(([name, at]) => ({place:p, key:norm(name), label:name, note:`${at.length > 2 ? at[at.length - 1] + '〜' + at[0] : at.join('・')}：${p.name}`})),
  ]);
  index.push({place:houses[0], key:norm('個人住宅 PH personal housing'), label:'個人住宅（PH）', note:`${num(houses.length)}か所`});

  function readColors() {
    for (const name of ['sheet-desk','map-paper','map-label','map-label-2','map-halo','map-outline','map-casing','map-station-fill','map-station-ring','map-house','map-building','map-building-line','map-selection','map-selection-fill','map-line-shadow','map-line-gloss','font-text','fs-caption','fs-footnote','fs-callout','weight-semibold'])
      colors[name] = T('--' + name);
  }
  // Excel's patterned fills: the background colour with stripes, dots or a grid in the pattern colour.
  // Hatched cells mark the stations (each in its line's colour). The tile keeps its screen size.
  const hatches = new Map();
  function hatch(fill, kind, ink) {
    const key = fill + kind + ink + cam.zoom;
    if (hatches.has(key)) return hatches.get(key);
    const tile = document.createElement('canvas'); tile.width = tile.height = 8;
    const t = tile.getContext('2d'); t.fillStyle = fill; t.fillRect(0, 0, 8, 8); t.fillStyle = ink; t.strokeStyle = ink;
    const heavy = /^dark/.test(kind) ? 4 : 2;
    if (/Horizontal/.test(kind)) t.fillRect(0, 0, 8, heavy);
    else if (/Vertical/.test(kind)) t.fillRect(0, 0, heavy, 8);
    else if (/Down|Up/.test(kind)) { t.lineWidth = heavy*.7; t.beginPath(); for (const o of [-8, 0, 8]) { if (/Down/.test(kind)) { t.moveTo(o, 0); t.lineTo(o + 8, 8); } else { t.moveTo(o, 8); t.lineTo(o + 8, 0); } } t.stroke(); }
    else if (/Grid|Trellis/.test(kind)) { t.fillRect(0, 0, 8, heavy/2); t.fillRect(0, 0, heavy/2, 8); }
    else { const step = /gray125|gray0625|lightGray/.test(kind) ? 4 : 2; for (let y = 0; y < 8; y += step) for (let x = (y/step) % 2 ? step/2 : 0; x < 8; x += step) t.fillRect(x, y, 1, 1); }
    const pattern = ctx.createPattern(tile, 'repeat');
    pattern.setTransform(new DOMMatrix().scale(1/cam.zoom));
    if (hatches.size > 64) hatches.clear();
    hatches.set(key, pattern);
    return pattern;
  }
  function redraw() { if (mode === 'diagram') { renderDiagram(); return; } if (!queued) { queued = true; requestAnimationFrame(() => { queued = false; draw(); }); } }
  // Excel lays cell text out from the top left; a merged cell wraps inside its box, an unmerged one runs on to the right.
  function textLines(p) {
    if (p._lines) return p._lines;
    ctx.font = `${M.font}px ${colors['font-text']}`;
    const lines = [], room = p.box[2] - 4;
    for (const part of p.text.split('\n')) {
      if (p.single) { lines.push(part); continue; }
      let current = '';
      for (const ch of part) { if (current && ctx.measureText(current + ch).width > room) { lines.push(current); current = ch; } else current += ch; }
      lines.push(current);
    }
    return (p._lines = lines);
  }
  function draw() {
    const ratio = Math.min(devicePixelRatio || 1, 2);
    view = {w:canvas.clientWidth, h:canvas.clientHeight};
    if (canvas.width !== Math.round(view.w*ratio) || canvas.height !== Math.round(view.h*ratio)) { canvas.width = Math.round(view.w*ratio); canvas.height = Math.round(view.h*ratio); }
    ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
    ctx.fillStyle = colors['sheet-desk']; ctx.fillRect(0, 0, view.w, view.h);
    const x0 = cam.x, y0 = cam.y, x1 = cam.x + view.w/cam.zoom, y1 = cam.y + view.h/cam.zoom, px = 1/cam.zoom;
    const visible = (x, y, w, h) => x + w >= x0 && x <= x1 && y + h >= y0 && y <= y1;
    const worldText = layers.labels && M.font*cam.zoom >= 7;
    ctx.save(); ctx.translate(-cam.x*cam.zoom, -cam.y*cam.zoom); ctx.scale(cam.zoom, cam.zoom);
    ctx.fillStyle = colors['map-paper']; ctx.fillRect(0, 0, M.width, M.height);
    if (layers.areas) {
      // Merged ranges are the buildings' footprints; filled cells (roads, rivers, coloured blocks) go on top.
      ctx.fillStyle = colors['map-building'];
      for (const [x, y, w, h] of M.blocks) if (visible(x, y, w, h)) ctx.fillRect(x, y, w, h);
      for (const [x, y, w, h, fill, kind, ink] of M.areas) if (visible(x, y, w, h)) { ctx.fillStyle = kind ? hatch(fill, kind, ink) : fill; ctx.fillRect(x, y, w + px*.5, h + px*.5); }
      ctx.strokeStyle = colors['map-building-line']; ctx.lineWidth = px; ctx.beginPath();
      for (const [x, y, w, h] of M.blocks) if (visible(x, y, w, h)) ctx.rect(x, y, w, h);
      ctx.stroke();
    }
    if (layers.houses) {
      ctx.fillStyle = colors['map-house'];
      for (const h of houses) if (visible(...h.box)) { const [x, y, w, ht] = h.box, mw = Math.max(w, 5*px), mh = Math.max(ht, 5*px); ctx.fillRect(x + (w - mw)/2, y + (ht - mh)/2, mw, mh); }
    }
    // Bordered cells: the platforms drawn beside the lines and a few frames.
    ctx.strokeStyle = colors['map-station-ring']; ctx.lineWidth = px; ctx.beginPath();
    for (const [x, y, w, h, sides] of M.frames) if (visible(x, y, w, h)) {
      if (sides.includes('l')) { ctx.moveTo(x, y); ctx.lineTo(x, y + h); }
      if (sides.includes('r')) { ctx.moveTo(x + w, y); ctx.lineTo(x + w, y + h); }
      if (sides.includes('t')) { ctx.moveTo(x, y); ctx.lineTo(x + w, y); }
      if (sides.includes('b')) { ctx.moveTo(x, y + h); ctx.lineTo(x + w, y + h); }
    }
    ctx.stroke();
    if (layers.lines) {
      const width = Math.max(20, 3.5*px);
      const order = [...M.lines].sort((a, b) => (a.id === activeLine) - (b.id === activeLine));
      ctx.lineCap = 'round'; ctx.lineJoin = 'round';
      for (const line of order) {
        ctx.globalAlpha = activeLine && line.id !== activeLine ? .2 : 1;
        ctx.beginPath(); for (const [ax, ay, bx, by] of line.segments) { ctx.moveTo(ax, ay); ctx.lineTo(bx, by); }
        // A soft shadow and a highlight down the middle lift the line off roads and neighbouring lines.
        ctx.save(); ctx.shadowColor = colors['map-line-shadow']; ctx.shadowBlur = 6; ctx.shadowOffsetY = 2;
        ctx.strokeStyle = colors['map-casing']; ctx.lineWidth = width + (line.id === activeLine ? 4 : 2)*px; ctx.stroke(); ctx.restore();
        ctx.strokeStyle = line.color; ctx.lineWidth = width; ctx.stroke();
        ctx.save(); ctx.translate(0, -width*.12); ctx.strokeStyle = colors['map-line-gloss']; ctx.lineWidth = width*.28; ctx.stroke(); ctx.restore();
      }
      ctx.globalAlpha = 1;
    }
    if (area) {
      // A district opened from elsewhere (#area=x,y,w,h: the 3D model of the business district): its outline.
      const [x, y, w, h] = area;
      ctx.strokeStyle = colors['map-selection']; ctx.lineWidth = 3*px; ctx.setLineDash([10*px, 6*px]); ctx.strokeRect(x, y, w, h); ctx.setLineDash([]);
    }
    if (selected) {
      const pad = 4*px, [x, y, w, h] = selected.box;
      ctx.fillStyle = colors['map-selection-fill']; ctx.fillRect(x - pad, y - pad, w + pad*2, h + pad*2);
      ctx.strokeStyle = colors['map-selection']; ctx.lineWidth = 2.5*px; ctx.strokeRect(x - pad, y - pad, w + pad*2, h + pad*2);
    }
    const cellText = list => {
      ctx.textAlign = 'left'; ctx.textBaseline = 'top'; ctx.lineJoin = 'round'; ctx.lineWidth = 3*px; ctx.strokeStyle = colors['map-halo'];
      for (const p of list) {
        if (!visible(p.box[0], p.box[1], p.single ? p.box[2] + 600 : p.box[2], p.box[3]) || (p.kind === 'house' && !layers.houses)) continue;
        const lines = textLines(p), [x, y, w, h] = p.box, lh = M.font*1.25;
        ctx.font = `${p.kind === 'station' ? colors['weight-semibold'] + ' ' : ''}${M.font}px ${colors['font-text']}`;
        ctx.fillStyle = colors['map-label'];
        ctx.save(); if (!p.single) { ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip(); }
        lines.forEach((line, i) => { const ty = y + 2 + i*lh; if (!p.single && ty > y + h) return; ctx.strokeText(line, x + 2, ty); ctx.fillText(line, x + 2, ty); });
        ctx.restore();
      }
    };
    if (worldText) cellText(places);
    const world = ctx.getTransform();
    ctx.restore();

    // Markers, and names while the cell text is too small to read, keep their screen size.
    const taken = [], drawn = new Map();
    const fits = r => !taken.some(t => r[0] < t[0] + t[2] && r[0] + r[2] > t[0] && r[1] < t[1] + t[3] && r[1] + r[3] > t[1]);
    const caption = parseFloat(colors['fs-caption']) || 12, footnote = parseFloat(colors['fs-footnote']) || 13;
    function label(text, [sx, sy], {size=caption, weight='', color=colors['map-label'], force=false, align='center'}={}) {
      if (sx < -300 || sx > view.w + 300 || sy < -40 || sy > view.h + 40) return false;
      ctx.font = `${weight} ${size}px ${colors['font-text']}`;
      const w = ctx.measureText(text).width, left = align === 'left' ? sx : sx - w/2, r = [left - 3, sy - size/2 - 2, w + 6, size + 4];
      if (!force && !fits(r)) return false;
      // The same name (a street drawn over many cells) is repeated only when far apart.
      const near = (drawn.get(text) || []).some(([x, y]) => Math.hypot(x - sx, y - sy) < 260);
      if (!force && near) return false;
      drawn.set(text, [...(drawn.get(text) || []), [sx, sy]]);
      taken.push(r); ctx.textAlign = align; ctx.textBaseline = 'middle';
      ctx.lineWidth = 3; ctx.lineJoin = 'round'; ctx.strokeStyle = colors['map-halo']; ctx.strokeText(text, sx, sy);
      ctx.fillStyle = color; ctx.fillText(text, sx, sy); return true;
    }
    if (layers.stations) {
      for (const p of stations) {
        const dim = activeLine && !p.lines.includes(activeLine), stops = stopPoints(p).map(toScreen), r = stops.length > 1 ? 6 : 5;
        ctx.globalAlpha = dim ? .3 : 1;
        if (stops.length > 1) {
          // An interchange: the station cell (hatched in the sheet) is outlined, and every line stops at its edge.
          const [bx, by] = toScreen([p.box[0], p.box[1]]), [ex, ey] = toScreen([p.box[0] + p.box[2], p.box[1] + p.box[3]]);
          const x0 = Math.min(bx, ...stops.map(q => q[0])) - 4, y0 = Math.min(by, ...stops.map(q => q[1])) - 4;
          const x1 = Math.max(ex, ...stops.map(q => q[0])) + 4, y1 = Math.max(ey, ...stops.map(q => q[1])) + 4;
          ctx.beginPath(); ctx.roundRect(x0, y0, x1 - x0, y1 - y0, 6);
          ctx.strokeStyle = colors['map-station-fill']; ctx.lineWidth = 6; ctx.stroke();
          ctx.strokeStyle = colors['map-station-ring']; ctx.lineWidth = 2.5; ctx.stroke();
        }
        for (const [sx, sy] of stops) {
          ctx.beginPath(); ctx.arc(sx, sy, r, 0, Math.PI*2); ctx.fillStyle = colors['map-station-fill']; ctx.fill();
          ctx.lineWidth = stops.length > 1 ? 3 : 2; ctx.strokeStyle = colors['map-station-ring']; ctx.stroke();
          taken.push([sx - r, sy - r, r*2, r*2]);
        }
        ctx.globalAlpha = 1;
      }
    }
    // Station names stay readable on top of the interchange markers.
    if (worldText) { ctx.save(); ctx.setTransform(world); if (layers.stations) cellText(stations); ctx.restore(); return; }
    const anchor = p => p.single ? [toScreen([p.box[0], p.box[1] + p.box[3]/2]), 'left'] : [toScreen(center(p)), 'center'];
    if (selected) { const [at, align] = anchor(selected); label(short(selected.name, 28), at, {size:footnote, weight:colors['weight-semibold'], force:true, align}); }
    if (layers.stations) for (const p of stations) {
      if (p === selected || (activeLine && !p.lines.includes(activeLine))) continue;
      // The name cell, else beside the marker on the right, left, above or below.
      ctx.font = `${colors['weight-semibold']} ${caption}px ${colors['font-text']}`;
      const half = ctx.measureText(p.name).width/2 + 12, [mx, my] = toScreen(marker(p));
      [toScreen(center(p)), [mx + half, my], [mx - half, my], [mx, my - 16], [mx, my + 16]].some(at => label(p.name, at, {weight:colors['weight-semibold']}));
    }
    if (layers.labels && cam.zoom >= .12) {
      for (const p of named) {
        if (p === selected || !visible(...p.box)) continue;
        if (p.box[2]*p.box[3]*cam.zoom*cam.zoom < 600 && p.kind !== 'street' && cam.zoom < .35) continue;
        const [at, align] = anchor(p);
        label(short(p.name), at, {align, color:p.kind === 'street' ? colors['map-label-2'] : colors['map-label']});
      }
    }
  }

  function clamp(z) { return Math.max(fitZoom() * .6, Math.min(4, z)); }
  function bounds() {
    let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
    for (const [x, y, w, h] of [...places.map(p => p.box), ...M.areas]) { x0 = Math.min(x0, x); y0 = Math.min(y0, y); x1 = Math.max(x1, x + w); y1 = Math.max(y1, y + h); }
    return [x0, y0, x1, y1];
  }
  const extent = bounds();
  function fitZoom(box=extent) { return Math.min((canvas.clientWidth - 40)/(box[2] - box[0]), (canvas.clientHeight - 40)/(box[3] - box[1])); }
  function fitTo(box) { cam.zoom = Math.min(fitZoom(box), 1.2); cam.x = (box[0] + box[2])/2 - canvas.clientWidth/(2*cam.zoom); cam.y = (box[1] + box[3])/2 - canvas.clientHeight/(2*cam.zoom); redraw(); }
  function zoomAt(sx, sy, factor) { const wx = cam.x + sx/cam.zoom, wy = cam.y + sy/cam.zoom; cam.zoom = clamp(cam.zoom*factor); cam.x = wx - sx/cam.zoom; cam.y = wy - sy/cam.zoom; redraw(); }
  function focus(p) {
    const [cx, cy] = center(p); cam.zoom = Math.max(cam.zoom, p.kind === 'street' ? .35 : .8);
    cam.x = cx - canvas.clientWidth/(2*cam.zoom); cam.y = cy - canvas.clientHeight/(2*cam.zoom); redraw();
  }

  function hit(sx, sy) {
    if (layers.stations) {
      const s = stations.find(p => [marker(p), ...stopPoints(p)].some(q => { const [x, y] = toScreen(q); return Math.hypot(x - sx, y - sy) < 11; }));
      if (s) return s;
    }
    const wx = cam.x + sx/cam.zoom, wy = cam.y + sy/cam.zoom, inside = p => wx >= p.box[0] && wx <= p.box[0] + p.box[2] && wy >= p.box[1] && wy <= p.box[1] + p.box[3];
    if (layers.houses) {
      const reach = 4/cam.zoom;
      const h = houses.find(p => { const [cx, cy] = center(p); return Math.abs(cx - wx) < p.box[2]/2 + reach && Math.abs(cy - wy) < p.box[3]/2 + reach; });
      if (h) return h;
    }
    const found = places.filter(p => p.kind !== 'house' && inside(p)).sort((a, b) => (a.kind === 'street') - (b.kind === 'street') || a.box[2]*a.box[3] - b.box[2]*b.box[3]);
    return found[0] || null;
  }

  function lineChip(l) { return `<button class="map-chip" data-line="${l.id}"><span class="map-swatch" style="background:${l.color}"></span>${esc(l.name)}</button>`; }
  function placeDetail(p) {
    const links = [`<a class="link" href="${archive({view:'records', type:'r', item:p.record})}">アーカイブの項目を開く ›</a>`];
    if (p.kind !== 'house') links.push(`<a class="link" href="${archive({view:'records', query:p.name})}">この名前で横断検索 ›</a>`);
    links.push(`<a class="link" href="${cellLink(p)}">元シートのセルを見る ›</a>`);
    if (inModel(p)) links.push(`<a class="link" href="${modelHref()}">この一帯の3Dモデルを見る ›</a>`);
    let body = '';
    if (p.kind === 'station') links.unshift(mode === 'map' ? '<button class="link" data-mode="diagram">路線図で見る ›</button>' : '<button class="link" data-mode="map">市内地図でこの駅を見る ›</button>');
    if (p.kind === 'station') {
      body += `<h3>乗り入れる路線</h3>` + (p.lines.length ? p.lines.map(id => {
        const l = lineById.get(id), at = l.stations.indexOf(p.id), n = l.stations.length, step = d => byId.get(l.stations[l.loop ? (at + d + n) % n : at + d]), prev = step(-1), next = step(1);
        return `<div>${lineChip(l)}<div class="map-stops">${prev ? `<button class="text-button" data-place="${prev.id}">‹ ${esc(prev.name)}</button>` : '<span></span>'}${next ? `<button class="text-button" data-place="${next.id}">${esc(next.name)} ›</button>` : ''}</div></div>`;
      }).join('') : '<p>地図上で接する線がありません。</p>');
    }
    if (p.kind === 'house') body += `<p>地図の「PH」は個人住宅（personal housing）の記号です。この地図には${num(houses.length)}か所あります。</p>`;
    if (p.floorGuide?.length) {
      // Every floor from the top entry down, numbered by the floor table's shared column A; repeated occupants are kept per floor.
      const tenant = t => `<a class="text-button" href="${archive({view:'records', type:'r', item:t.record})}">${esc(t.name)}</a>`;
      const occupant = f => {
        if (!f.text) return '<span class="muted">（記入なし）</span>';
        let rest = esc(f.text);
        for (const t of f.tenants) rest = rest.replace(esc(t.name), tenant(t));
        return rest;
      };
      const top = p.floorGuide[0], bottom = p.floorGuide[p.floorGuide.length - 1];
      body += `<h3>フロアガイド <small>${esc(bottom.label)}〜${esc(top.label)}</small></h3><ol class="map-floors">${p.floorGuide.map(f => `<li class="${f.floor < 0 ? 'below' : ''}"><span class="map-floor">${esc(f.label)}</span><span>${occupant(f)}</span></li>`).join('')}</ol><p class="map-note">階はフロア表（Sheet2）のA列から読んでいます。A列はすべてのビルに共通です。</p>`;
      if (p.floorRecord) links.push(`<a class="link" href="${archive({view:'records', type:'r', item:p.floorRecord})}">フロア表の項目を開く ›</a>`);
    }
    if (p.tenants?.length) body += `<h3>${p.kind === 'building' ? '地図のセルに書かれた入居者' : '同じセルに書かれた名前'} ${num(p.tenants.length)}件</h3><ul>${p.tenants.map(t => `<li><a class="text-button" href="${archive({view:'records', type:'r', item:t.record})}">${esc(t.name)}</a>${p.kind === 'building' ? `<small>${t.floors ? esc(t.floors) : 'フロア表に同じ名前なし'}</small>` : ''}</li>`).join('')}</ul>`;
    return `<p class="eyebrow">${KIND[p.kind]}</p><h2>${esc(p.name)}</h2>${body}<div class="map-actions">${links.join('')}</div>`;
  }
  function lineDetail(l) {
    return `<p class="eyebrow">路線</p><h2><span class="map-swatch" style="background:${l.color}"></span> ${esc(l.name)}</h2><p>駅 ${num(l.stations.length)}か所。${l.loop ? '環状線で、' + esc(byId.get(l.stations[0]).name) + 'から一周する順' : '線をたどった順'}に並べています。</p><ul>${l.stations.map((id, i) => { const p = byId.get(id); return `<li><button class="text-button" data-place="${id}">${esc(p.name)}</button><small>${p.lines.length > 1 ? '乗り換え ' + p.lines.length + '路線' : ''}</small></li>`; }).join('')}</ul><div class="map-actions"><button class="link" data-line="">路線の選択を解除</button></div>`;
  }
  function overview() {
    const count = k => places.filter(p => p.kind === k).length;
    return `<p class="eyebrow">${esc(M.sourceName)} / ${esc(M.sheetName)}</p><h2>LM市内</h2><p>駅 ${num(count('station'))}・ビル ${num(count('building'))}・施設 ${num(count('place') + count('park'))}・通り ${num(count('street'))}・個人住宅 ${num(houses.length)}か所。地図の建物や駅を押すと、ここに詳細を表示します。</p>${M.model ? modelNote() : ''}`;
  }
  // The 3D model LM.blend: its buildings stand in one district of this map (the author's word, M.model).
  // The overview always offers it; the dashed outline (#area=…) shows where.
  const modelHref = () => './index.html#' + new URLSearchParams({view:'theme', theme:M.model.theme, anchor:M.model.block});
  const inModel = p => { if (!M.model) return false; const [x, y, w, h] = M.model.area, [px, py] = center(p); return px >= x && px <= x + w && py >= y && py <= y + h; };
  function modelNote() {
    const shown = area && area.join() === M.model.area.join();
    return `<h3>ビル街の3Dモデル</h3><p>${shown ? '点線の範囲は' : 'N Wエンド駅からサウスエンド駅までの、二本の川にはさまれた一帯は'}、作者によるとビル街の3Dモデル（${esc(M.model.source)}）の建物がある一帯です。</p><p class="map-model-links"><a class="link" href="${modelHref()}">3Dモデルを見る ›</a>${shown ? '' : '<button class="link" data-model-area="1">地図で一帯を囲む ›</button>'}</p>`;
  }
  function renderDetail() { $('map-detail').innerHTML = selected ? placeDetail(selected) : activeLine ? lineDetail(lineById.get(activeLine)) : overview(); }
  function renderLines() { $('map-lines').innerHTML = M.lines.map(l => `<button class="map-line${l.id === activeLine ? ' active' : ''}" data-line="${l.id === activeLine ? '' : l.id}" aria-pressed="${l.id === activeLine}"><span class="map-swatch" style="background:${l.color}"></span>${esc(l.name)}<small>${l.loop ? '環状・' : ''}${num(l.stations.length)}駅</small></button>`).join(''); }
  function save() {
    const params = new URLSearchParams({...(mode === 'diagram' ? {view:'diagram'} : {}), ...(selected ? {place:selected.id} : {}), ...(activeLine ? {line:activeLine} : {}), ...(area ? {area:area.join(',')} : {})});
    try { history.replaceState(null, '', params.size ? '#' + params : location.pathname); } catch { /* file:// */ }
  }
  function select(p, move=false) {
    // The route diagram holds only stations; anything else is shown on the city map.
    if (p && mode === 'diagram' && p.kind !== 'station') { mode = 'map'; showMode(); }
    selected = p; renderDetail(); save(); if (p && move && mode === 'map') focus(p); else redraw();
  }
  function showMode() {
    const diagram = mode === 'diagram';
    $('map-diagram').toggleAttribute('hidden', !diagram);  // SVG elements have no hidden property
    canvas.hidden = diagram; $('map-tip').hidden = true; $('map-stage').classList.toggle('diagram', diagram);
    document.querySelector('.map-zoom').hidden = diagram; $('map-layer-section').hidden = diagram;
    document.querySelectorAll('.map-views button').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.view === mode)));
  }
  function setMode(next) {
    mode = next === 'diagram' && M.diagram ? 'diagram' : 'map'; showMode(); renderDetail(); save();
    if (mode === 'map') { fitTo(extent); if (selected) focus(selected); } else redraw();
  }

  // Route diagram: stations keep their order left to right and top to bottom; spacing and bends are evened out.
  const measure = document.createElement('canvas').getContext('2d');
  function renderDiagram() {
    const D = M.diagram, svg = $('map-diagram');
    if (!D) return;
    const U = 54, V = 54, left = 0, top = 0, size = parseFloat(colors['fs-callout']) || 15;
    const P = ([gx, gy]) => [left + gx*U, top + gy*V];
    const order = [...M.lines].sort((a, b) => (a.id === activeLine) - (b.id === activeLine));
    let html = '';
    const segments = [];
    for (const l of order) {
      const pts = D.paths[l.id].map(P), dim = activeLine && l.id !== activeLine ? ' dg-dim' : '';
      for (let i = 1; i < pts.length; i++) segments.push([pts[i - 1], pts[i]]);
      const list = pts.map(q => q.join(',')).join(' ');
      html += `<polyline class="dg-casing${dim}" points="${list}" stroke-width="11"/><polyline class="dg-line${dim}" points="${list}" stroke="${l.color}" stroke-width="8"/>`;
    }
    measure.font = `${size}px ${colors['font-text']}`;
    const placed = [], hits = r => segments.reduce((n, [a, b]) => { for (let t = 0; t <= 1; t += .05) { const x = a[0] + (b[0] - a[0])*t, y = a[1] + (b[1] - a[1])*t; if (x > r[0] - 7 && x < r[0] + r[2] + 7 && y > r[1] - 7 && y < r[1] + r[3] + 7) return n + 1; } return n; }, 0);
    const overlaps = r => placed.filter(t => r[0] < t[0] + t[2] && r[0] + r[2] > t[0] && r[1] < t[1] + t[3] && r[1] + r[3] > t[1]).length;
    for (const p of stations) {
      const [x, y] = P(D.stations[p.id]), big = p.lines.length > 1, w = measure.measureText(p.name).width, gap = big ? 15 : 12;
      const options = [[x + gap, y + size*.35, 'start', [x + gap, y - size*.6, w, size*1.2]], [x - gap, y + size*.35, 'end', [x - gap - w, y - size*.6, w, size*1.2]],
        [x, y - gap - 2, 'middle', [x - w/2, y - gap - size, w, size*1.2]], [x, y + gap + size*.8, 'middle', [x - w/2, y + gap - 2, w, size*1.2]],
        // Diagonal corners, for interchanges where lines leave on every side.
        [x - gap*.7, y + gap + size*.9, 'end', [x - gap*.7 - w, y + gap, w, size*1.2]], [x + gap*.7, y + gap + size*.9, 'start', [x + gap*.7, y + gap, w, size*1.2]],
        [x - gap*.7, y - gap - 2, 'end', [x - gap*.7 - w, y - gap - size, w, size*1.2]], [x + gap*.7, y - gap - 2, 'start', [x + gap*.7, y - gap - size, w, size*1.2]]];
      const best = options.map((o, i) => [hits(o[3])*30 + overlaps(o[3])*20 + i, o]).sort((a, b) => a[0] - b[0])[0][1];
      placed.push(best[3]);
      const cls = ['dg-stop', p === selected ? 'selected' : '', activeLine && !p.lines.includes(activeLine) ? 'dg-dim' : ''].join(' ');
      const mark = big ? `<rect x="${x - 11}" y="${y - 11}" width="22" height="22" rx="11" stroke-width="3.5"/>` : `<circle cx="${x}" cy="${y}" r="6.5" stroke-width="2.5"/>`;
      html += `<g class="${cls}" data-place="${p.id}" tabindex="0" role="button" aria-label="${esc(p.name)}${big ? '（乗り換え ' + p.lines.length + '路線）' : ''}">${mark}<text x="${best[0]}" y="${best[1]}" text-anchor="${best[2]}">${esc(p.name)}</text></g>`;
    }
    // Fit the view to the lines and every label; room is left at the top for the view switch.
    const all = [...placed, ...Object.values(D.stations).map(g => { const [x, y] = P(g); return [x - 12, y - 12, 24, 24]; })];
    const bx = Math.min(...all.map(r => r[0])) - 24, by = Math.min(...all.map(r => r[1])) - 72;
    const bw = Math.max(...all.map(r => r[0] + r[2])) + 24 - bx, bh = Math.max(...all.map(r => r[1] + r[3])) + 24 - by;
    svg.setAttribute('viewBox', `${bx} ${by} ${bw} ${bh}`);
    svg.innerHTML = html;
  }
  function selectLine(id, move=true) {
    activeLine = id || null; selected = null; renderLines(); renderDetail(); save();
    const l = lineById.get(activeLine);
    if (l && move && mode === 'map') { let b = [Infinity, Infinity, -Infinity, -Infinity]; for (const [ax, ay, bx, by] of l.segments) b = [Math.min(b[0], ax, bx), Math.min(b[1], ay, by), Math.max(b[2], ax, bx), Math.max(b[3], ay, by)]; fitTo([b[0] - 200, b[1] - 200, b[2] + 200, b[3] + 200]); }
    else redraw();
  }

  let results = [], resultIndex = 0;
  function search() {
    const q = norm($('map-query').value);
    if (!q) { $('map-results').hidden = true; results = []; return; }
    const seen = new Set();
    results = index.filter(e => e.place && e.key.includes(q)).sort((a, b) => (b.key === q) - (a.key === q) || (b.key.startsWith(q)) - (a.key.startsWith(q)) || a.key.length - b.key.length)
      .filter(e => { const k = e.place.id + e.label; if (seen.has(k)) return false; seen.add(k); return true; }).slice(0, 60);
    resultIndex = 0; $('map-results').hidden = false;
    $('map-results').innerHTML = results.length ? results.map((e, i) => `<button data-result="${i}" class="${i === 0 ? 'active' : ''}"><span>${esc(e.label)}</span><small>${esc(short(e.note, 20))}</small></button>`).join('') : '<p>地図上に一致する名前がありません。</p>';
  }

  readColors();
  $('map-sheet').href = './sheet.html#' + new URLSearchParams({sheet:M.sheetId});
  $('map-layers').innerHTML = LAYERS.map(([k, name]) => `<label><input type="checkbox" data-layer="${k}" checked>${esc(name)}</label>`).join('');
  $('map-footnote').textContent = `${M.sourceName} の ${M.sheetName} のセル配置から描いた地図です。道路・川・建物はセルの塗り、地下鉄は1マス幅の色の線、駅は線に接する「〜駅」「〜前」のセル（原表では路線の色の斜線模様）です。線と建物の色は原表のままで、距離や方位は測れません。PH は個人住宅（personal housing）の記号です。`;
  $('map-loading').hidden = true;
  renderLines();

  document.addEventListener('click', e => {
    const el = e.target.closest('[data-line],[data-place],[data-result],[data-view],[data-mode],[data-model-area]');
    if (!el) return;
    if (el.dataset.modelArea) { const [x, y, w, h] = area = M.model.area; if (mode !== 'map') { mode = 'map'; showMode(); } fitTo([x - 150, y - 150, x + w + 150, y + h + 150]); renderDetail(); save(); return; }
    if (el.dataset.view || el.dataset.mode) setMode(el.dataset.view || el.dataset.mode);
    else if (el.dataset.result) { const r = results[Number(el.dataset.result)]; if (r) { if (r.place.kind !== 'station') activeLine = null; renderLines(); select(r.place, true); } }
    else if (el.dataset.place) select(byId.get(el.dataset.place), true);
    else selectLine(el.dataset.line);
  });
  $('map-layers').addEventListener('change', e => { layers[e.target.dataset.layer] = e.target.checked; redraw(); });
  $('map-search').addEventListener('submit', e => { e.preventDefault(); search(); const r = results[resultIndex]; if (r) select(r.place, true); });
  $('map-query').addEventListener('input', search);
  $('map-query').addEventListener('keydown', e => {
    if (!results.length || !['ArrowDown','ArrowUp'].includes(e.key)) return;
    e.preventDefault(); resultIndex = (resultIndex + (e.key === 'ArrowDown' ? 1 : -1) + results.length) % results.length;
    $('map-results').querySelectorAll('button').forEach((b, i) => { b.classList.toggle('active', i === resultIndex); if (i === resultIndex) b.scrollIntoView({block:'nearest'}); });
  });
  $('map-zoom-in').onclick = () => zoomAt(view.w/2, view.h/2, 1.5);
  $('map-zoom-out').onclick = () => zoomAt(view.w/2, view.h/2, 1/1.5);
  $('map-fit').onclick = () => fitTo(extent);

  const local = e => { const r = canvas.getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; };
  const tip = $('map-tip');
  canvas.addEventListener('wheel', e => { e.preventDefault(); const [sx, sy] = local(e); zoomAt(sx, sy, Math.exp(-e.deltaY * (e.ctrlKey ? .01 : .002))); }, {passive:false});
  canvas.addEventListener('pointerdown', e => {
    canvas.setPointerCapture(e.pointerId); pointers.set(e.pointerId, local(e)); tip.hidden = true;
    if (pointers.size === 1) drag = {start:local(e), cx:cam.x, cy:cam.y, moved:false};
    else { const [a, b] = [...pointers.values()]; pinch = {d:Math.hypot(a[0] - b[0], a[1] - b[1]), zoom:cam.zoom}; drag = null; }
  });
  canvas.addEventListener('pointermove', e => {
    const at = local(e);
    if (pointers.has(e.pointerId)) pointers.set(e.pointerId, at);
    if (pinch && pointers.size === 2) {
      const [a, b] = [...pointers.values()], d = Math.hypot(a[0] - b[0], a[1] - b[1]);
      zoomAt((a[0] + b[0])/2, (a[1] + b[1])/2, pinch.zoom*d/pinch.d/cam.zoom); return;
    }
    if (drag) {
      const dx = at[0] - drag.start[0], dy = at[1] - drag.start[1];
      if (Math.hypot(dx, dy) > 4) { drag.moved = true; canvas.classList.add('dragging'); }
      if (drag.moved) { cam.x = drag.cx - dx/cam.zoom; cam.y = drag.cy - dy/cam.zoom; redraw(); }
      return;
    }
    const p = hit(...at);
    canvas.classList.toggle('pointing', !!p);
    if (p !== hovered) { hovered = p; tip.hidden = !p; if (p) tip.textContent = `${p.name}（${KIND[p.kind]}）`; }
    if (p) { tip.style.left = Math.min(at[0] + 14, view.w - tip.offsetWidth - 8) + 'px'; tip.style.top = (at[1] + 16) + 'px'; }
  });
  const release = e => {
    if (drag && !drag.moved && e.type === 'pointerup') { const p = hit(...local(e)); select(p); if (p) canvas.focus({preventScroll:true}); }
    pointers.delete(e.pointerId); if (pointers.size < 2) pinch = null; drag = null; canvas.classList.remove('dragging');
  };
  canvas.addEventListener('pointerup', release); canvas.addEventListener('pointercancel', release);
  canvas.addEventListener('pointerleave', () => { tip.hidden = true; hovered = null; });
  canvas.addEventListener('keydown', e => {
    const move = {ArrowLeft:[-80, 0], ArrowRight:[80, 0], ArrowUp:[0, -80], ArrowDown:[0, 80]}[e.key];
    if (move) { e.preventDefault(); cam.x += move[0]/cam.zoom; cam.y += move[1]/cam.zoom; redraw(); }
    else if (['+', '='].includes(e.key)) { e.preventDefault(); zoomAt(view.w/2, view.h/2, 1.5); }
    else if (e.key === '-') { e.preventDefault(); zoomAt(view.w/2, view.h/2, 1/1.5); }
    else if (e.key === 'Escape') select(null);
  });
  window.addEventListener('resize', redraw);
  $('map-diagram').addEventListener('keydown', e => { const g = e.target.closest('.dg-stop'); if (g && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); select(byId.get(g.dataset.place)); } });
  matchMedia('(prefers-color-scheme: dark)').addEventListener?.('change', () => { readColors(); redraw(); });

  function restore() {
    const params = new URLSearchParams(location.hash.slice(1));
    mode = params.get('view') === 'diagram' && M.diagram ? 'diagram' : 'map'; showMode();
    activeLine = lineById.has(params.get('line')) ? params.get('line') : null; renderLines();
    const a = (params.get('area') || '').split(',').map(Number);
    area = a.length === 4 && a.every(Number.isFinite) && a[2] > 0 && a[3] > 0 ? a : null;
    const p = byId.get(params.get('place'));
    if (p) { selected = p; renderDetail(); if (mode === 'map') { fitTo(extent); focus(p); } else redraw(); }
    else if (activeLine) selectLine(activeLine, mode === 'map');
    else if (area && mode === 'map') { selected = null; renderDetail(); fitTo([area[0] - 150, area[1] - 150, area[0] + area[2] + 150, area[1] + area[3] + 150]); }
    else { selected = null; renderDetail(); if (mode === 'map') fitTo(extent); else redraw(); }
  }
  window.addEventListener('hashchange', restore);
  restore();
})();
