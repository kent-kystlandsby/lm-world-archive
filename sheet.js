'use strict';
(() => {
  const sheets=window.WORLD_SHEETS||[];
  const $=id=>document.getElementById(id);
  const T=name=>getComputedStyle(document.documentElement).getPropertyValue(name).trim();
  const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const normalize=v=>String(v).normalize('NFKC').toLowerCase().trim();
  if(!sheets.length){$('sheet-loading').textContent='配置データがありません。索引を更新してください。';return;}
  const canvas=$('sheet-canvas');const ctx=canvas.getContext('2d');
  let sheet,selection=null,matches=[],matchIndex=-1,drag=null,cam={x:0,y:0,zoom:1},screen={width:0,height:0};
  const groups=new Map();for(const s of sheets){if(!groups.has(s.sourceName))groups.set(s.sourceName,[]);groups.get(s.sourceName).push(s);}
  $('sheet-select').innerHTML=[...groups].map(([name,ss])=>`<optgroup label="${esc(name)}">${ss.map(s=>`<option value="${s.id}">${esc(name)} / ${esc(s.name)}</option>`).join('')}</optgroup>`).join('');
  function save(){try{history.replaceState(null,'','#'+new URLSearchParams({sheet:sheet.id,...(selection?{cell:selection.cell}:{})}));}catch{}}
  // Patterned fills (Excel's stripes, dots and grids) in the pattern colour over the fill; the tile keeps its screen size.
  const hatches=new Map();
  function hatch(style){const key=style.fill+style.pattern+style.patternColor+cam.zoom;if(hatches.has(key))return hatches.get(key);
    const tile=document.createElement('canvas');tile.width=tile.height=8;const t=tile.getContext('2d');t.fillStyle=style.fill;t.fillRect(0,0,8,8);t.fillStyle=t.strokeStyle=style.patternColor;
    const kind=style.pattern,heavy=/^dark/.test(kind)?4:2;
    if(/Horizontal/.test(kind))t.fillRect(0,0,8,heavy);else if(/Vertical/.test(kind))t.fillRect(0,0,heavy,8);
    else if(/Down|Up/.test(kind)){t.lineWidth=heavy*.7;t.beginPath();for(const o of [-8,0,8]){if(/Down/.test(kind)){t.moveTo(o,0);t.lineTo(o+8,8);}else{t.moveTo(o,8);t.lineTo(o+8,0);}}t.stroke();}
    else if(/Grid|Trellis/.test(kind)){t.fillRect(0,0,8,heavy/2);t.fillRect(0,0,heavy/2,8);}
    else{const step=/gray125|gray0625|lightGray/.test(kind)?4:2;for(let y=0;y<8;y+=step)for(let x=(y/step)%2?step/2:0;x<8;x+=step)t.fillRect(x,y,1,1);}
    const pattern=ctx.createPattern(tile,'repeat');pattern.setTransform(new DOMMatrix().scale(1/cam.zoom));if(hatches.size>64)hatches.clear();hatches.set(key,pattern);return pattern;}
  function draw(){
    if(!sheet)return;
    const ratio=Math.min(devicePixelRatio||1,2);screen={width:canvas.clientWidth,height:canvas.clientHeight};
    if(canvas.width!==Math.round(screen.width*ratio)||canvas.height!==Math.round(screen.height*ratio)){canvas.width=Math.round(screen.width*ratio);canvas.height=Math.round(screen.height*ratio);}
    ctx.setTransform(ratio,0,0,ratio,0,0);ctx.fillStyle=T('--sheet-desk');ctx.fillRect(0,0,screen.width,screen.height);
    ctx.translate(-cam.x*cam.zoom,-cam.y*cam.zoom);ctx.scale(cam.zoom,cam.zoom);
    ctx.fillStyle=T('--sheet-paper');ctx.fillRect(0,0,sheet.width,sheet.height);
    const visible=box=>box[0]+box[2]>=cam.x&&box[0]<=cam.x+screen.width/cam.zoom&&box[1]+box[3]>=cam.y&&box[1]<=cam.y+screen.height/cam.zoom;
    for(const p of sheet.paint){if(!visible(p))continue;const style=sheet.styles[p[4]];if(style.fill){ctx.fillStyle=style.pattern?hatch(style):style.fill;ctx.fillRect(p[0],p[1],p[2],p[3]);}if(style.border&&cam.zoom>.2){ctx.strokeStyle=T('--sheet-grid');ctx.lineWidth=.5/cam.zoom;ctx.strokeRect(p[0],p[1],p[2],p[3]);}}
    for(const c of sheet.cells){if(!visible(c.box))continue;const [x,y,w,h]=c.box;const style=sheet.styles[c.style];
      if(cam.zoom>.5&&w>0&&h>0){ctx.strokeStyle=T('--sheet-cell-line');ctx.lineWidth=.5/cam.zoom;ctx.strokeRect(x,y,w,h);}
      const font=Math.max(9,style.font*4/3);if(font*cam.zoom<3.5)continue;
      ctx.save();ctx.beginPath();ctx.rect(x,y,Math.max(w,1),Math.max(h,1));ctx.clip();ctx.fillStyle=c.type==='e'?T('--sheet-error'):style.color;ctx.font=`${style.bold?'bold ':''}${font}px ${T('--font-text')}`;ctx.textBaseline='top';
      let label=c.type==='e'&&c.value==='#VALUE!'?'[画像・数式エラー]':c.display;
      const lines=[];
      for(const part of label.split('\n')){let current='';for(const ch of part){if(style.wrap&&current&&ctx.measureText(current+ch).width>w-6){lines.push(current);current=ch;}else current+=ch;}lines.push(current);}
      for(let i=0;i<lines.length;i++){const yy=y+3+i*font*1.25;if(yy>y+h)break;const width=ctx.measureText(lines[i]).width;const xx=style.align==='center'?x+(w-width)/2:style.align==='right'?x+w-width-3:x+3;ctx.fillText(lines[i],xx,yy);}
      ctx.restore();
    }
    if(selection){const b=selection.box;ctx.strokeStyle=T('--sheet-selection');ctx.lineWidth=3/cam.zoom;ctx.strokeRect(...b);ctx.fillStyle=T('--sheet-selection-fill');ctx.fillRect(...b);}
    $('zoom-level').textContent=Math.round(cam.zoom*100)+'%';
  }
  function fit(){cam.zoom=Math.max(.015,Math.min(.9,(canvas.clientWidth-30)/sheet.width,(canvas.clientHeight-30)/sheet.height));cam.x=-15/cam.zoom;cam.y=-15/cam.zoom;draw();}
  function zoom(factor){const cx=cam.x+screen.width/(2*cam.zoom),cy=cam.y+screen.height/(2*cam.zoom);cam.zoom=Math.max(.015,Math.min(8,cam.zoom*factor));cam.x=cx-screen.width/(2*cam.zoom);cam.y=cy-screen.height/(2*cam.zoom);draw();}
  function select(cell,focus=false){selection=cell;if(focus){const [x,y,w,h]=cell.box;cam.zoom=Math.max(.5,Math.min(2,(canvas.clientWidth-100)/Math.max(w,180),(canvas.clientHeight-100)/Math.max(h,80)));cam.x=x+w/2-canvas.clientWidth/(2*cam.zoom);cam.y=y+h/2-canvas.clientHeight/(2*cam.zoom);}
    const query=new URLSearchParams({view:'records',query:cell.display});$('sheet-selection').innerHTML=`<strong>${esc(cell.cell)}</strong>　${esc(cell.display)}${cell.type==='e'?'（Excelに保存されたエラー値）':''}<a href="./index.html#${query}">この語を横断検索 ›</a>`;save();draw();
  }
  function renderTree(nodes){const children=new Map();for(const n of nodes){const key=n.parent||'';if(!children.has(key))children.set(key,[]);children.get(key).push(n);}const visit=(key,seen=new Set())=>`<ul class="org-tree">${(children.get(key)||[]).filter(n=>!seen.has(n.id)).map(n=>`<li><span>${esc(n.name)}</span>${visit(n.id,new Set([...seen,n.id]))}</li>`).join('')}</ul>`;return visit('');}
  function load(id,cellref=''){
    sheet=sheets.find(s=>s.id===id)||sheets[0];$('sheet-select').value=sheet.id;selection=null;matches=[];matchIndex=-1;$('sheet-query').value='';$('match-count').textContent='';$('sheet-matches').innerHTML='';
    document.title=sheet.sourceName+' / '+sheet.name+' — シートの配置';$('sheet-description').textContent=`${sheet.sourceName} / ${sheet.name} · ${sheet.cells.length.toLocaleString('ja-JP')}セル · 結合範囲 ${sheet.merges.length.toLocaleString('ja-JP')}件。ドラッグで移動、ホイールで拡大縮小。`;
    $('sheet-index').href='./index.html#'+new URLSearchParams({view:'records',source:sheet.sourceId,section:sheet.name});
    $('sheet-diagrams').hidden=!sheet.diagrams.length;$('sheet-diagrams').innerHTML=sheet.diagrams.map(d=>`<h2>${esc(d.title)}</h2><p class="muted">SmartArtに保存されている親子接続</p>${renderTree(d.nodes)}`).join('');
    $('sheet-loading').hidden=true;$('sheet-selection').textContent=sheet.diagrams.length?'このシートのSmartArtは、画面下の組織ツリーで読めます。':'セルをクリックすると内容と出典を確認できます。';fit();const cell=sheet.cells.find(c=>c.cell===cellref);if(cell)select(cell,true);else save();
  }
  function search(){const q=normalize($('sheet-query').value);matches=q?sheet.cells.filter(c=>normalize(c.display).includes(q)||normalize(c.cell)===q):[];matchIndex=matches.length?0:-1;$('match-count').textContent=q?matches.length+'件':'';renderMatches();if(matches.length)select(matches[0],true);}
  function renderMatches(){$('prev-match').disabled=!matches.length;$('next-match').disabled=!matches.length;$('sheet-matches').innerHTML=matches.slice(0,100).map((c,i)=>`<button data-match="${i}" class="${i===matchIndex?'active':''}">${esc(c.cell)} · ${esc(c.display.slice(0,90))}</button>`).join('');if(matches.length>100)$('sheet-matches').insertAdjacentHTML('beforeend','<span class="muted">先頭100件を表示。矢印で全件を移動できます。</span>');}
  function step(delta){if(!matches.length)return;matchIndex=(matchIndex+delta+matches.length)%matches.length;select(matches[matchIndex],true);renderMatches();$('match-count').textContent=(matchIndex+1)+' / '+matches.length+'件';}
  $('sheet-select').addEventListener('change',()=>load($('sheet-select').value));$('sheet-search-form').addEventListener('submit',e=>{e.preventDefault();search();});$('sheet-matches').addEventListener('click',e=>{const b=e.target.closest('[data-match]');if(!b)return;matchIndex=Number(b.dataset.match);select(matches[matchIndex],true);renderMatches();});
  $('zoom-in').onclick=()=>zoom(1.5);$('zoom-out').onclick=()=>zoom(1/1.5);$('zoom-fit').onclick=fit;$('zoom-reset').onclick=()=>zoom(1/cam.zoom);$('prev-match').onclick=()=>step(-1);$('next-match').onclick=()=>step(1);
  canvas.addEventListener('wheel',e=>{e.preventDefault();zoom(e.deltaY<0?1.15:1/1.15);},{passive:false});
  canvas.addEventListener('pointerdown',e=>{drag={x:e.clientX,y:e.clientY,cx:cam.x,cy:cam.y,moved:false};canvas.setPointerCapture(e.pointerId);});
  canvas.addEventListener('pointermove',e=>{if(!drag)return;const dx=e.clientX-drag.x,dy=e.clientY-drag.y;if(Math.hypot(dx,dy)>4)drag.moved=true;cam.x=drag.cx-dx/cam.zoom;cam.y=drag.cy-dy/cam.zoom;draw();});
  canvas.addEventListener('pointerup',e=>{if(drag&&!drag.moved){const rect=canvas.getBoundingClientRect();const x=(e.clientX-rect.left)/cam.zoom+cam.x,y=(e.clientY-rect.top)/cam.zoom+cam.y;const cell=sheet.cells.find(c=>x>=c.box[0]&&x<=c.box[0]+c.box[2]&&y>=c.box[1]&&y<=c.box[1]+c.box[3]);if(cell)select(cell);}drag=null;});
  canvas.addEventListener('pointercancel',()=>{drag=null;});canvas.addEventListener('keydown',e=>{const movement={ArrowLeft:[-100,0],ArrowRight:[100,0],ArrowUp:[0,-100],ArrowDown:[0,100]}[e.key];if(movement){e.preventDefault();cam.x+=movement[0]/cam.zoom;cam.y+=movement[1]/cam.zoom;draw();}else if(['+','='].includes(e.key)){e.preventDefault();zoom(1.5);}else if(e.key==='-'){e.preventDefault();zoom(1/1.5);}});
  window.addEventListener('resize',draw);window.addEventListener('popstate',()=>{const p=new URLSearchParams(location.hash.slice(1));load(p.get('sheet'),p.get('cell'));});
  const params=new URLSearchParams(location.hash.slice(1));load(params.get('sheet'),params.get('cell'));
})();
