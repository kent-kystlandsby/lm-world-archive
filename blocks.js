'use strict';
// Whole blocks: a table, a grid, a tree, slides or pages read as the author laid them out.
// Each renderer returns HTML; rows and cells open the archive item (data-open="r:<id>").
window.Blocks = (() => {
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const num = n => Number(n).toLocaleString('ja-JP');
  const LIMIT = 40;
  const TYPE = {table:'表', people:'一覧', matrix:'行と列の表', floors:'フロア表', tree:'階層図', slides:'スライド', pages:'PDFのページ', document:'本文', gallery:'画像', places:'地図の名前', layout:'配置資料', wiki:'Wikiページ', nationmap:'地図', model:'3Dモデル'};

  let recordById = new Map();
  function setup(records) { recordById = new Map(records.map(r => [r.id, r])); }
  const recordsOf = b => b.records.map(id => recordById.get(id)).filter(Boolean);
  const cellText = c => c.image ? '' : (c.display ?? c.value ?? '');
  const picture = (c, cls = 'block-thumb') => c.image ? `<img class="${cls}" src="${esc(c.image.src)}" alt="${esc(c.image.alt || c.label || '')}" loading="lazy">` : '';
  const more = (b, total, shown) => total > shown ? `<button class="block-more" data-expand="${b.id}">残り${num(total - shown)}件も表示</button>` : '';

  // A table: one row per record, columns in the sheet's order; grouped tables show their headings as rows.
  function table(b, open) {
    const rows = recordsOf(b);
    const columns = b.columns?.length ? [...new Set(b.columns)] : [...new Set(rows.flatMap(r => (r.cells || []).map(c => c.label).filter(Boolean)))];
    const shown = open ? rows : rows.slice(0, LIMIT);
    let last = '';
    const body = shown.map(r => {
      const group = b.grouped ? (r.context || []).join(' › ') : '';
      const head = group && group !== last ? `<tr class="block-group"><th colspan="${columns.length}">${esc(group)}</th></tr>` : '';
      last = group || last;
      return head + `<tr data-open="r:${r.id}" tabindex="0">${columns.map(l => { const c = (r.cells || []).find(c => c.label === l); return `<td>${c ? (c.image ? picture(c) : esc(cellText(c))) : ''}</td>`; }).join('')}</tr>`;
    }).join('');
    return `<div class="table-scroll block-table-wrap"><table class="block-table"><thead><tr>${columns.map(l => `<th>${esc(l)}</th>`).join('')}</tr></thead><tbody>${body}</tbody></table></div>${more(b, rows.length, shown.length)}`;
  }

  // A list of people or profiles: the name, then the first lines of what is written about them.
  function people(b, open) {
    // Careers come in the order of the people list: the most realistic first (scripts/plausibility.py), then the
    // most ties to the rest of the archive (scripts/ties.py).
    const ties = r => r.ties ? r.ties.links.length + r.ties.words.length : -1;
    const realism = r => r.plausibility ? r.plausibility.score : -1;
    const rows = recordsOf(b).slice().sort((x, y) => realism(y) - realism(x) || ties(y) - ties(x));
    const shown = open ? rows : rows.slice(0, LIMIT);
    return `<ul class="block-people">${shown.map(r => {
      const cells = (r.cells || []).filter(c => cellText(c).trim() && cellText(c).trim() !== r.title.trim());
      const lines = cells.slice(0, 3).map(c => `<span>${c.label && !/^[A-Z]+\d+$/.test(c.label) ? `<small>${esc(c.label)}</small>` : ''}${esc(cellText(c))}</span>`).join('');
      const pic = (r.cells || []).find(c => c.image);
      return `<li><button data-open="r:${r.id}">${pic ? picture(pic, 'block-avatar') : ''}<strong>${esc(r.title)}</strong>${lines}${(r.cells || []).length > 4 ? `<small class="block-count">${num((r.cells || []).length)}項目</small>` : ''}</button></li>`;
    }).join('')}</ul>${more(b, rows.length, shown.length)}`;
  }

  // Rows and columns as written (the curriculum: one column per year).
  function matrix(b, open) {
    const rows = open ? b.rows : b.rows.slice(0, LIMIT);
    return `<div class="table-scroll block-matrix-wrap"><table class="block-matrix"><thead><tr><th>${esc(b.rowLabel || '')}</th>${b.columns.map(c => `<th>${esc(c)}</th>`).join('')}</tr></thead><tbody>${rows.map(row => `<tr><th>${esc(row.head)}</th>${row.cells.map(c => c ? `<td><button data-open="r:${c.record}">${esc(c.text)}</button></td>` : '<td class="none"></td>').join('')}</tr>`).join('')}</tbody></table></div>${more(b, b.rows.length, rows.length)}`;
  }

  // The floor table: column A's floor numbers are shared by every building, so floors line up across buildings.
  function floors(b) {
    const tops = b.columns.map((_, i) => b.rows.findIndex(r => r.cells[i]));
    const bottoms = b.columns.map((_, i) => b.rows.length - 1 - [...b.rows].reverse().findIndex(r => r.cells[i]));
    const occupant = (cell, row, i) => {
      if (row < tops[i] || row > bottoms[i]) return '<td class="outside"></td>';
      if (!cell) return '<td class="vacant"><span class="muted">記入なし</span></td>';
      let html = esc(cell.text);
      for (const t of cell.tenants) html = html.replace(esc(t.name), `<button class="text-button" data-open="r:${t.record}">${esc(t.name)}</button>`);
      return `<td class="${cell.tenants.length ? 'tenant' : 'shared'}">${html}</td>`;
    };
    return `<div class="table-scroll block-floors-wrap"><table class="block-floors"><thead><tr><th>階</th>${b.columns.map((c, i) => `<th>${esc(c)}<small>${esc(b.rows[bottoms[i]].head)}〜${esc(b.rows[tops[i]].head)}</small></th>`).join('')}</tr></thead><tbody>${b.rows.map((row, r) => `<tr class="${row.floor < 0 ? 'below' : ''}${row.floor === 1 ? ' ground' : ''}"><th>${esc(row.head)}</th>${row.cells.map((c, i) => occupant(c, r, i)).join('')}</tr>`).join('')}</tbody></table></div>`;
  }

  // A hierarchy (org chart, mind map): nested lists with lines.
  function tree(b) {
    const nodes = b.nodes || [];
    const kids = new Map();
    const ids = new Set(nodes.map(n => n.id));
    for (const n of nodes) { const k = ids.has(n.parent) ? n.parent : ''; if (!kids.has(k)) kids.set(k, []); kids.get(k).push(n); }
    const visit = (id, depth, seen) => {
      const list = (kids.get(id) || []).filter(n => !seen.has(n.id));
      if (!list.length) return '';
      let group = '';
      return `<ul class="block-tree${depth ? '' : ' root'}">${list.map(n => {
        const label = n.group && n.group !== group ? `<li class="block-tree-group">${esc(n.group)}</li>` : '';
        group = n.group || '';
        const name = n.record ? `<button class="text-button" data-open="r:${n.record}">${esc(n.name)}</button>` : `<span>${esc(n.name)}</span>`;
        return label + `<li><span class="block-node">${name}${n.note ? `<small>${esc(n.note)}</small>` : ''}</span>${visit(n.id, depth + 1, new Set([...seen, n.id]))}</li>`;
      }).join('')}</ul>`;
    };
    return `<div class="block-tree-wrap">${visit('', 0, new Set())}</div>`;
  }

  function slides(b) {
    return `<div class="block-slides">${b.slides.map((s, i) => `<figure><img src="${esc(s.src)}" alt="スライド${s.n || i + 1}" loading="lazy" width="${s.width}" height="${s.height}"><figcaption>スライド ${s.n || i + 1}${s.record ? ` · <button class="text-button" data-open="r:${s.record}">文字を読む</button>` : ''}${(s.people || []).map(id => ` · <button class="text-button" data-open="r:${id}">この人の経歴 ›</button>`).join('')}</figcaption></figure>`).join('')}</div>`;
  }

  function pages(b) {
    return `<div class="block-pages">${b.pages.map((p, i) => `<figure><img src="${esc(p.src)}" alt="${i + 1}ページ目" loading="lazy" width="${p.width}" height="${p.height}"><figcaption>${i + 1}ページ</figcaption></figure>`).join('')}</div>`;
  }

  // A 3D model (LM.blend): the views Blender rendered (scripts/render_blend.py), the first one large,
  // and where its buildings are on the city map (mapArea, outlined there).
  function model(b) {
    const link = b.mapArea ? `<p><a class="link" href="./map.html#area=${b.mapArea.join(',')}">市内地図でこの一帯を見る ›</a></p>` : '';
    return `${link}<div class="block-model">${b.images.map(i => `<figure><img src="${esc(i.src)}" alt="${esc(i.caption)}" loading="lazy" width="${i.width}" height="${i.height}"><figcaption>${esc(i.caption)}</figcaption></figure>`).join('')}</div>`;
  }

  function documentBlock(b) {
    return `<div class="block-document">${recordsOf(b).map((r, i) => `<section>${i ? `<h4>${esc(r.title.split('\n')[0])}</h4>` : ''}${r.text.split(/\n{2,}/).map(p => `<p>${esc(p)}</p>`).join('')}</section>`).join('')}</div>`;
  }

  function gallery(b) {
    // File names a camera or image generator made up say nothing about the picture: show only names the author chose.
    const named = alt => !/^(gemini_generated_image|img|dsc|image|screenshot|スクリーンショット)[_\s-]/i.test(alt);
    // A lone picture with a made-up file name is described by the block's title (e.g. 帝室設計社のロゴ).
    // A caption (the university a logo of the 大学ロゴ folder belongs to, scripts/logos.py) names it.
    const alt = i => i.caption || (named(i.alt) || b.images.length > 1 ? i.alt : b.title);
    const caption = i => i.caption || (named(i.alt) ? i.alt.replace(/\.[a-z]+$/i, '') : '');
    return `<div class="block-gallery">${b.images.map(i => `<figure title="${esc(alt(i))}"><img src="${esc(i.src)}" alt="${esc(alt(i))}" loading="lazy">${caption(i) ? `<figcaption>${esc(caption(i))}</figcaption>` : ''}</figure>`).join('')}</div>`;
  }

  function places(b, open, sheetHref) {
    const rows = recordsOf(b);
    const city = rows.some(r => r.onMap);
    const names = rows.filter(r => r.kind !== 'tenant');
    const shown = open ? names : names.slice(0, 80);
    return `${city ? '<p><a class="button-primary" href="./map.html">市内地図で見る ›</a></p>' : `<p><a class="link" href="${sheetHref}">配置図として見る ›</a></p>`}<div class="block-chips">${shown.map(r => `<button data-open="r:${r.id}">${esc(r.title)}</button>`).join('')}</div>${more(b, names.length, shown.length)}`;
  }

  function layout(b, open, sheetHref) {
    const r = recordsOf(b)[0];
    const text = r ? (r.cells || []).map(cellText).filter(t => t.trim()).slice(0, 24).join(' / ') : '';
    return `<p class="block-layout">${esc(text)}${r && (r.cells || []).length > 24 ? ' …' : ''}</p><p><a class="link" href="${sheetHref}">元シートの配置で見る ›</a>${r ? ` <button class="text-button" data-open="r:${r.id}">項目として開く</button>` : ''}</p>`;
  }

  // The national map: states as shapes to hover and press, places as dots; the panel beside it lists the states.
  function nationMap(b) {
    const [x, y, w, h] = b.viewBox;
    const named = b.areas.filter(a => a.name);
    const areas = b.areas.map(a => `<path class="nm-area nm-${a.kind} nm-tone-${a.tone}" d="${a.d}"${a.name ? ` data-area="${a.id}" data-block="${b.id}"><title>${esc(a.name)}</title></path>` : '></path>'}`).join('');
    const bridges = b.bridges.map(([x1, y1, x2, y2]) => `<line class="nm-bridge" x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}"/>`).join('');
    const parks = b.parks.map(p => `<ellipse class="nm-park" cx="${p.x}" cy="${p.y}" rx="${p.rx}" ry="${p.ry}"/><text class="nm-park-label" x="${p.x}" y="${p.y + 8}" font-size="24">${esc(p.name)}</text>`).join('');
    const names = named.filter(a => a.label).map(({name, label: l}) => `<text class="nm-area-label" x="${l.x}" y="${l.y}" font-size="${l.size}"${l.vertical ? ' writing-mode="vertical-rl"' : ''}>${esc(name)}</text>`).join('');
    const dots = b.places.map(p => `<g class="nm-place nm-place-${p.kind}" data-open="r:${p.record}" tabindex="-1"><circle cx="${p.x}" cy="${p.y}" r="${p.kind === 'capital' ? 14 : 11}"/>${p.kind === 'capital' ? `<circle class="nm-capital-core" cx="${p.x}" cy="${p.y}" r="6"/>` : ''}<text x="${p.labelX}" y="${p.labelY}" font-size="${p.size}" text-anchor="${p.anchor}">${esc(p.name)}</text></g>`).join('');
    return `<div class="nation-map" id="nm-${b.id}"><div class="nm-stage"><svg class="nm-svg" viewBox="${x} ${y} ${w} ${h}" role="img" aria-label="ラテンミトラン連邦皇国の地図。${named.length}の州・区域と${b.places.length}の場所。"><g>${areas}</g><g>${bridges}</g><g>${parks}</g><g aria-hidden="true">${names}</g><g>${dots}</g></svg></div><p class="nm-stage-hint">地図は横にずらして見られます。</p><div class="nm-panel" aria-live="polite">${nationPanel(b, '')}</div></div>`;
  }
  function nationPanel(b, id) {
    const area = b.areas.find(a => a.id === id && a.name);
    const byId = new Map(b.places.map(p => [p.record, p]));
    if (!area) {
      const named = b.areas.filter(a => a.name);
      return `<p class="nm-hint">州を押すと、その州の都市が出ます。</p><ul class="nm-list">${named.map(a => `<li><button data-area="${a.id}" data-block="${b.id}"><span>${esc(a.name)}</span><small>${esc(a.note || (a.places.length ? a.places.map(r => byId.get(r).name).join('・') : a.type))}</small></button></li>`).join('')}</ul>`;
    }
    const places = a => a.places.map(r => byId.get(r));
    return `<p class="eyebrow">${esc(area.type)}</p><h4 class="nm-title">${esc(area.name)}</h4>${area.note ? `<p class="nm-note">${esc(area.note)}<button class="text-button" data-open="r:${b.noteRecord}">Wiki「地方区分」より</button></p>` : ''}<ul class="nm-places">${places(area).map(p => `<li><button data-open="r:${p.record}"><span>${esc(p.name)}</span><small>${esc(p.label)}</small></button></li>`).join('') || '<li class="muted">地図に都市の印はありません。</li>'}</ul><div class="nm-actions">${places(area).some(p => p.name === 'ラテンミクレン') && window.WORLD_DATA?.mapPreview ? '<a class="link" href="./map.html">ラテンミクレンの市内地図（LM市内地図） ›</a>' : ''}<button class="link" data-search="${esc(area.name)}">「${esc(area.name)}」をアーカイブ内で検索 ›</button><button class="text-button" data-area="" data-block="${b.id}">州の一覧に戻る</button></div>`;
  }

  function render(b, {open = false, sheetHref = '#', wikiAction = ''} = {}) {
    const body = {table, people, matrix, floors, tree, slides, pages, document: documentBlock, gallery, places, layout, nationmap: nationMap, model}[b.type];
    if (b.type === 'wiki') return `<p>${wikiAction}</p>`;
    return body ? body(b, open, sheetHref) : '';
  }

  // Markdown for reuse in writing: tables as pipe tables, trees as nested lists.
  function markdown(b, title) {
    const lines = [`## ${title || b.title}`];
    const cell = v => String(v ?? '').replace(/\|/g, '／').replace(/\n+/g, ' ');
    if (b.type === 'matrix' || b.type === 'floors') {
      lines.push(`| ${b.type === 'floors' ? '階' : (b.rowLabel || '')} | ${b.columns.map(cell).join(' | ')} |`, `|${' --- |'.repeat(b.columns.length + 1)}`);
      for (const row of b.rows) lines.push(`| ${cell(row.head)} | ${row.cells.map(c => cell(c?.text || '')).join(' | ')} |`);
    } else if (b.type === 'tree') {
      const kids = new Map(); const ids = new Set(b.nodes.map(n => n.id));
      for (const n of b.nodes) { const k = ids.has(n.parent) ? n.parent : ''; if (!kids.has(k)) kids.set(k, []); kids.get(k).push(n); }
      const walk = (id, depth) => (kids.get(id) || []).forEach(n => { lines.push(`${'  '.repeat(depth)}- ${n.name}`); walk(n.id, depth + 1); });
      walk('', 0);
    } else if (b.type === 'table') {
      const rows = recordsOf(b);
      const columns = [...new Set(rows.flatMap(r => (r.cells || []).map(c => c.label).filter(Boolean)))];
      lines.push(`| ${columns.map(cell).join(' | ')} |`, `|${' --- |'.repeat(columns.length)}`);
      for (const r of rows) lines.push(`| ${columns.map(l => cell(cellText((r.cells || []).find(c => c.label === l) || {}))).join(' | ')} |`);
    } else if (b.type === 'nationmap') {
      const byId = new Map(b.places.map(p => [p.record, p]));
      for (const a of b.areas.filter(a => a.name)) lines.push(`- ${a.name}（${a.type}）${a.places.length ? '：' + a.places.map(r => byId.get(r).name + (byId.get(r).kind === 'city' && !byId.get(r).note ? '' : `（${byId.get(r).label}）`)).join('、') : ''}`);
    } else if (b.type === 'slides' || b.type === 'pages') {
      (b.slides || b.pages).forEach((s, i) => lines.push(`### ${b.type === 'slides' ? 'スライド' : 'ページ'} ${i + 1}`, s.text || ''));
    } else {
      for (const r of recordsOf(b)) lines.push(`### ${r.title}`, ...(r.cells ? r.cells.filter(c => cellText(c).trim()).map(c => `- ${c.label && !/^[A-Z]+\d+$/.test(c.label) ? c.label + '：' : ''}${cellText(c)}`) : [r.text]));
    }
    return lines.join('\n');
  }

  const size = b => b.type === 'nationmap' ? b.areas.filter(a => a.name).length : b.type === 'matrix' || b.type === 'floors' ? b.rows.length : b.type === 'tree' ? b.nodes.length : b.type === 'slides' ? b.slides.length : b.type === 'pages' ? b.pages.length : b.type === 'gallery' || b.type === 'model' ? b.images.length : b.records.length;
  const unit = b => ({matrix:'行', floors:'階', tree:'項目', slides:'枚', pages:'ページ', gallery:'枚', model:'枚', nationmap:'州・区域'}[b.type] || '件');

  return {setup, render, markdown, TYPE, size, unit, recordsOf, nationPanel};
})();
