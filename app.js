'use strict';
(() => {
  const D = window.WORLD_DATA;
  if (!D) { document.querySelector('main').textContent = '索引データが見つかりません。scripts/import_sources.py を実行してください。'; return; }
  const $ = id => document.getElementById(id);
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const normal = v => String(v).normalize('NFKC').toLocaleLowerCase().replace(/\s+/g, ' ').trim();
  const sourceById = new Map(D.sources.map(s => [s.id, s]));
  const recordById = new Map(D.records.map(r => [r.id, r]));
  const careers = D.records.filter(r=>r.profileType==='career');
  const catById = new Map(D.categories.map(c => [c.id, c.name]));
  const labels = {online:'オンラインのみ', imported:'本文を収録済み', catalogued:'資料名を登録', error:'読み込みエラー'};
  const descriptions = {government:'政府機関、組織、行政のしくみ',economy:'企業、産業、事業と戦略特区',education:'大学、研究機関、授業と学問',places:'街の地名、建物、鉄道と交通',people:'人物のプロフィールと経歴',society:'思想、社会、フォーラム',other:'その他の設定資料'};
  const ICONS = {bookmark:'<path d="M7 3.5h10v17l-5-3.6-5 3.6z"/>','bookmark-fill':'<path class="filled" d="M7 3.5h10v17l-5-3.6-5 3.6z"/>'};
  const icon = name => `<svg class="icon" viewBox="0 0 24 24" aria-hidden="true">${ICONS[name]}</svg>`;
  const num = n => n.toLocaleString('ja-JP');
  const size = n => n > 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.ceil(n / 1024)} KB`;
  let bookmarks;
  try { const saved = JSON.parse(localStorage.getItem('world-archive-bookmarks-v2') || '[]'); bookmarks = new Set(Array.isArray(saved) ? saved.filter(x => typeof x === 'string') : []); } catch { bookmarks = new Set(); }
  const X=window.ExcelView;
  const B=window.Blocks;
  B.setup(D.records);
  const blocks=D.blocks||[];
  const blockById=new Map(blocks.map(b=>[b.id,b]));
  const blocksOf=sid=>blocks.filter(b=>b.sourceId===sid);
  // Themes: the archive arranged by subject. A file is only ever the 出典 (source) of a block, never its title.
  const themes=D.themes||[];
  const themeById=new Map(themes.map(t=>[t.id,t]));
  const themeBlocks=t=>t.blocks.map(id=>blockById.get(id)).filter(Boolean);
  // A theme that is only a wiki page opens that page itself (no page in between).
  const wikiOnly=t=>{const list=t?themeBlocks(t):[];return list.length&&list.every(b=>b.type==='wiki')?list[0].sourceId:'';};
  function toPage(){const sid=state.view==='theme'&&wikiOnly(themeById.get(state.theme));if(sid){state.view='page';state.source=sid;state.theme='';state.anchor='';}}
  const originOf=b=>b.origin||[sourceById.get(b.sourceId)?.name,b.section].filter(Boolean).join(' · ');
  const originsOf=list=>[...new Set(list.map(b=>b.origin||sourceById.get(b.sourceId)?.name).filter(Boolean))];
  const expanded=new Set();
  // Each field is marked by a shape of the world itself instead of a stock circle or diamond: a state of the
  // national map (scripts/nation_map.py), and for 都市・交通 the three subway lines (mapPreview). Which state
  // stands for which field means nothing; it only keeps one shape per field. The shapes are masks
  // (--shape-<field>), so their color is still a token (--tint, --shade, --field).
  const SHAPE_OF={government:'首皇州',economy:'グエストニア州',education:'ミット州',people:'エカトリエン州',society:'ウェストファトメーラ州',other:'ミータリ州'};
  (()=>{
    const nation=D.blocks.find(b=>b.type==='nationmap'), svg=(box,body)=>`url("data:image/svg+xml,${encodeURIComponent(`<svg xmlns='http://www.w3.org/2000/svg' viewBox='${box}'>${body}</svg>`)}")`;
    const root=document.documentElement.style;
    for(const [field,name] of Object.entries(SHAPE_OF)){
      const area=nation?.areas.find(a=>a.name===name); if(!area) continue;
      const n=area.d.match(/-?\d+(?:\.\d+)?/g).map(Number), xs=n.filter((_,i)=>i%2===0), ys=n.filter((_,i)=>i%2===1);
      const [x,y]=[Math.min(...xs),Math.min(...ys)], w=Math.max(...xs)-x, h=Math.max(...ys)-y, m=Math.max(w,h);
      root.setProperty('--shape-'+field,svg(`${x-(m-w)/2} ${y-(m-h)/2} ${m} ${m}`,`<path d='${area.d}'/>`));
    }
    const lines=D.mapPreview?.lines||[];
    if(lines.length){
      const pts=lines.flatMap(l=>l.path), xs=pts.map(p=>p[0]), ys=pts.map(p=>p[1]), [x,y]=[Math.min(...xs),Math.min(...ys)], w=Math.max(...xs)-x, h=Math.max(...ys)-y, m=Math.max(w,h)+3;
      root.setProperty('--shape-places',svg(`${x-(m-w)/2} ${y-(m-h)/2} ${m} ${m}`,lines.map(l=>`<path d='M${l.path.map(p=>p.join(' ')).join(' L')}${l.loop?' Z':''}' fill='none' stroke='currentColor' stroke-width='1.6' stroke-linejoin='round' stroke-linecap='round'/>`).join('')));
    }
  })();
  // Opening, once per tab (index.html decides). The country's states are drawn as thin lines; then each state's
  // outline slides onto a real line of the page behind (the bar under the menu, the edges of the search field and of
  // the field tiles, the top of the country band) and folds flat into it; then the white wall lifts and the page
  // comes in, its own lines exactly where the country's lines came to rest. A click or a key skips it.
  (()=>{
    const el=document.getElementById('intro'), root=document.documentElement; if(!el) return;
    if(!root.classList.contains('opening')){el.remove();return;}
    try{sessionStorage.setItem('lm-intro','1');}catch(e){}
    const nation=D.blocks.find(b=>b.type==='nationmap'), svg=document.getElementById('intro-country');
    const ms=name=>parseFloat(getComputedStyle(root).getPropertyValue(name))*1000;
    if(nation){const [x,y,w,h]=nation.viewBox;svg.setAttribute('viewBox',`${x} ${y} ${w} ${h}`);}
    else svg.remove();
    let done=false, frame=0;
    const finish=()=>{
      if(done) return; done=true; cancelAnimationFrame(frame);
      el.classList.add('land'); root.classList.remove('opening');
      setTimeout(()=>el.classList.add('out'),ms('--dur-slow')*0.6||500);
      setTimeout(()=>el.remove(),ms('--dur-slow')*1.8||1600);
    };
    // Lines of the page as they will stand once it has come in (entrance offsets are taken back out).
    const segments=()=>{
      const out=[], H=innerHeight, W=innerWidth;
      const add=(x1,y1,x2,y2)=>{if(Math.max(y1,y2)>=0&&Math.min(y1,y2)<=H&&Math.max(x1,x2)>=0&&Math.min(x1,x2)<=W)out.push([x1,y1,x2,y2]);};
      const box=node=>{const r=node.getBoundingClientRect(),t=new DOMMatrixReadOnly(getComputedStyle(node).transform);return {l:r.left-t.m41,r:r.right-t.m41,t:r.top-t.m42,b:r.bottom-t.m42};};
      const nav=document.querySelector('.globalnav'); if(nav){const r=nav.getBoundingClientRect();add(0,r.bottom,W,r.bottom);}
      const home=document.getElementById('home-view');
      if(home&&!home.hidden){
        const search=document.getElementById('hero-search'); if(search){const r=box(search);add(r.l,r.t,r.r,r.t);add(r.l,r.b,r.r,r.b);}
        const mosaic=document.getElementById('mosaic');
        if(mosaic){
          const m=mosaic.getBoundingClientRect();
          mosaic.querySelectorAll('.tile').forEach(t=>{
            const [l,tp,w,h]=['left','top','width','height'].map(k=>parseFloat(t.style[k])/100);
            const x1=m.left+m.width*l, y1=m.top+m.height*tp, x2=x1+m.width*w, y2=y1+m.height*h;
            add(x1,y1,x2,y1); if(l>0.001) add(x1,y1,x1,y2);
          });
          add(m.left,m.bottom,m.right,m.bottom);
        }
        const band=document.getElementById('country-band'); if(band){const r=band.getBoundingClientRect();add(r.left,r.top,r.right,r.top);}
      }
      const main=document.querySelector('#main h1:not([hidden])'); if(!out.length&&main){const r=main.getBoundingClientRect();add(r.left,r.bottom,r.right,r.bottom);}
      return out.sort((p,q)=>(p[1]+p[3])-(q[1]+q[3])||(p[0]-q[0]));
    };
    const morph=()=>{
      if(done||!nation) return finish();
      const lines=segments(); if(!lines.length) return finish();
      // From the map's units to the screen: the outline stays exactly where it was drawn.
      const r=svg.getBoundingClientRect(), [vx,vy,vw,vh]=nation.viewBox, k=Math.min(r.width/vw,r.height/vh);
      const ox=r.left+(r.width-vw*k)/2, oy=r.top+(r.height-vh*k)/2;
      const shapes=nation.areas.map(a=>a.d.split(/(?=M)/).map(part=>{const n=(part.match(/-?\d+(?:\.\d+)?/g)||[]).map(Number);const pts=[];for(let i=0;i+1<n.length;i+=2)pts.push([ox+(n[i]-vx)*k,oy+(n[i+1]-vy)*k]);return {pts,closed:/Z/i.test(part)};}).filter(p=>p.pts.length>1));
      // Each state goes to one line (left to right in the map, top to bottom in the page); along its outline the
      // points spread over the line out and back, so the shape folds flat into it.
      const order=shapes.map((sh,i)=>{const p=sh.flatMap(s=>s.pts);return [i,p.reduce((a,q)=>a+q[0],0)/p.length];}).sort((a,b)=>a[1]-b[1]).map(x=>x[0]);
      const targets=shapes.map(sh=>sh.map(s=>s.pts));
      order.forEach((idx,rank)=>{
        const [x1,y1,x2,y2]=lines[rank%lines.length];
        targets[idx]=shapes[idx].map(({pts})=>{
          const len=[0];for(let i=1;i<pts.length;i++)len.push(len[i-1]+Math.hypot(pts[i][0]-pts[i-1][0],pts[i][1]-pts[i-1][1]));
          const total=len[len.length-1]||1;
          return pts.map((_,i)=>{const u=1-Math.abs(2*len[i]/total-1);return [x1+(x2-x1)*u,y1+(y2-y1)*u];});
        });
      });
      el.classList.add('morph');
      svg.setAttribute('viewBox',`0 0 ${innerWidth} ${innerHeight}`);
      const paths=shapes.map(()=>{const p=document.createElementNS('http://www.w3.org/2000/svg','path');return p;});
      svg.replaceChildren(...paths);
      const dur=ms('--dur-slow')*1.8||1300, start=performance.now();
      const ease=t=>t<0.5?4*t*t*t:1-Math.pow(-2*t+2,3)/2;
      const step=now=>{
        const t=Math.min(1,(now-start)/dur), e=ease(t);
        shapes.forEach((sh,i)=>paths[i].setAttribute('d',sh.map((s,j)=>'M'+s.pts.map((p,q)=>{const g=targets[i][j][q];return `${(p[0]+(g[0]-p[0])*e).toFixed(1)} ${(p[1]+(g[1]-p[1])*e).toFixed(1)}`;}).join(' L')+(s.closed&&t<1?' Z':'')).join(' ')));
        if(t<1) frame=requestAnimationFrame(step); else finish();
      };
      frame=requestAnimationFrame(step);
      setTimeout(finish,dur+300);   // frames stop in a background tab: the page still comes in on time
    };
    // The lines start only once the page behind has been built (restore() runs at the end of this script):
    // drawing them while the page is being built makes them stutter.
    setTimeout(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>{
      if(done) return;
      if(nation) svg.innerHTML=nation.areas.map(a=>`<path pathLength="1" d="${a.d}"/>`).join('');
      // The lines move on before the drawing has quite settled: the eased draw is 97% done at 80% of its time and
      // the rest looks still, so the morph starts there (作者「最初の静止画ちょっと長い」「もう少し短く」).
      setTimeout(morph,(ms('--dur-draw')||1200)*0.8);
    })),0);
    el.addEventListener('click',finish); addEventListener('keydown',finish,{once:true});
  })();
  const FIELD=id=>`--field:var(--c-${id});--on-field:var(--on-${id});--shape:var(--shape-${id});--deco:var(--deco-${id})`;
  let state = {anchor:'',kind:'',view:'home',theme:'',query:'',category:'',source:'',section:'',sort:'source',page:1,layout:'cards',item:'',type:''};
  let filtered = [];
  let toastTimer;
  const PAGE_SIZE = 24;
  const searchable = new Map();
  D.sources.forEach(s => searchable.set('s:' + s.id, normal([s.name,s.path,catById.get(s.category),...s.sections].join(' '))));
  D.records.forEach(r => searchable.set('r:' + r.id, normal([r.title,r.text,r.section,sourceById.get(r.sourceId)?.name,catById.get(r.category)].join(' '))));
  function toast(message) { $('toast').textContent = message; $('toast').classList.add('show'); clearTimeout(toastTimer); toastTimer = setTimeout(() => $('toast').classList.remove('show'), 2300); }
  function highlight(value) {
    const str = String(value ?? '');
    const query = state.query.trim();
    // Escape before highlighting; only mark literal matching substrings.
    if (!query || query.length > 100) return esc(str);
    const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return str.split(new RegExp(`(${escaped})`, 'gi')).map((piece,i) => i % 2 ? `<mark>${esc(piece)}</mark>` : esc(piece)).join('');
  }
  function url() {
    const params = new URLSearchParams();
    for (const [k,v] of Object.entries(state)) if (v && !({view:'home',sort:'source',page:1,layout:'cards'}[k] === v)) params.set(k,String(v));
    return params.size ? '#' + params.toString() : location.pathname + location.search;
  }
  function writeURL(replace=false) { try { history[replace?'replaceState':'pushState'](null,'',url()); } catch { /* file:// restrictions in some browsers */ } }
  function navigate(patch, replace=false) {
    state = {...state,page:1,item:'',type:'',anchor:'',...patch};
    toPage();
    clearTimeout(searchTimer);
    if ($('detail').open) $('detail').close();
    closeMenu(); writeURL(replace); render();
  }
  function bookmarkButton(type,id) {
    const saved = bookmarks.has(type + ':' + id);
    return `<button class="bookmark" data-save="${type}:${id}" aria-label="${saved?'ブックマークから削除':'ブックマークに保存'}" aria-pressed="${saved}">${icon(saved?'bookmark-fill':'bookmark')}</button>`;
  }
  function status(s) { return `<span class="status-label ${esc(s.status)}">${labels[s.status] || '資料名を登録'}</span>`; }
  function sourceCard(s) {
    return `<article class="result-card"><button class="card-open" ${blocksOf(s.id).length&&s.format!=='WEB'?`data-source="${s.id}"`:`data-open="s:${s.id}"`}><div class="card-meta"><span class="file-format">${esc(s.format)}</span><span>${esc(catById.get(s.category))}</span></div><h3>${highlight(s.name)}</h3><p class="card-preview">${highlight(s.path)}${s.sections.length?'\n'+highlight(s.sections.join(' / ')):''}</p></button><div class="card-bottom"><span>${status(s)} · ${s.count?num(s.count)+'項目':size(s.size)}</span>${bookmarkButton('s',s.id)}</div></article>`;
  }
  // The capital ラテンミクレン and everything drawn on its city map (LM市内地図) link to that map.
  function cityMapLink(r,cls='link',short=false){
    if(!D.mapPreview) return '';
    if(r.mapPlace) return `<a class="${cls}" href="./map.html#place=${encodeURIComponent(r.mapPlace)}">${short?'市内地図':'LM市内地図でこの場所を見る'} ›</a>`;
    if(r.title==='ラテンミクレン') return `<a class="${cls}" href="./map.html">${short?'市内地図':'LM市内地図（ラテンミクレンの街）を開く'} ›</a>`;
    return '';
  }
  // A business card (名刺) and the career record of the same person open each other (scripts/cards.py).
  function cardLinks(r){
    const people=(r.people||[]).map(id=>recordById.get(id)).filter(Boolean);
    const cards=r.cards||[];
    return (people.length?`<p class="detail-actions">${people.map(p=>`<button class="button-primary" data-open="r:${p.id}">${esc(p.title)}の経歴を見る ›</button>`).join('')}</p>`:'')
      +(cards.length?`<section class="detail-cards"><h3>名刺</h3>${cards.map(c=>`<button class="detail-card" data-open="r:${c.record}"><img src="${esc(c.src)}" alt="${esc(r.title)}の名刺" loading="lazy"></button>`).join('')}</section>`:'');
  }
  // A career's ties to the rest of the archive (scripts/ties.py): records naming the person, and the
  // organisations of the career that are items themselves. The people list is ordered by their number.
  const tieCount=r=>r.ties?r.ties.links.length+r.ties.words.length:0;
  // How realistic the career reads, 1-10 (Claude's reading, scripts/plausibility.py): the people list's default order.
  const realism=r=>r.plausibility?r.plausibility.score:-1;
  function tiesHtml(r){
    const t=r.ties; if(!t||!tieCount(r)) return '';
    const links=t.links.map(id=>recordById.get(id)).filter(Boolean);
    return `<section class="detail-ties"><h3>ほかの資料とのつながり</h3>${links.length?`<h4>この人が出てくる記録</h4><div class="wiki-related">${links.map(o=>`<button data-open="r:${o.id}"><strong>${esc(o.title)}</strong><span>${esc(sourceById.get(o.sourceId)?.name||'')} · ${esc(o.location)}</span></button>`).join('')}</div>`:''}${t.words.length?`<h4>経歴に出てくる、資料に項目のある組織・学校</h4><div class="chips">${t.words.map(w=>`<button class="chip" data-cross="${esc(w)}">${esc(w)}</button>`).join('')}</div>`:''}</section>`;
  }
  function recordCard(r) {
    const s = sourceById.get(r.sourceId);
    if(r.profileType==='career') {
      const entries=r.cells.filter(c=>c.col===3);
      const years=r.cells.filter(c=>c.col===4);
      return `<article class="result-card career-card"><button class="card-open" data-open="r:${r.id}"><div class="card-meta"><span class="tag">人物経歴</span><span>${num(entries.length)} 件の記述${tieCount(r)?` · つながり ${num(tieCount(r))}`:''}</span></div><h3>${highlight(r.title)}</h3><p class="card-preview">${highlight(entries.slice(0,3).map(c=>c.display).join('\n'))}</p></button><div class="card-bottom"><span>${highlight(years.length?`${years[0].display} 〜 ${years[years.length-1].display}`:s.name)}</span><span class="card-links">${(r.cards||[]).slice(0,1).map(c=>`<button class="link" data-open="r:${c.record}">名刺 ›</button>`).join('')}${bookmarkButton('r',r.id)}</span></div></article>`;
    }
    return `<article class="result-card"><button class="card-open" data-open="r:${r.id}"><div class="card-meta"><span class="tag">${esc(catById.get(r.category))}</span><span>${esc(X.labels[r.kind]||X.labels.document)}</span></div><h3>${highlight(r.title)}</h3><p class="card-preview">${highlight(r.text.slice(0,600))}</p></button><div class="card-bottom"><span>${esc(s.name)}</span><span class="card-links">${cityMapLink(r,'link',true)}${bookmarkButton('r',r.id)}</span></div></article>`;
  }
  const webPeople = new Map();
  D.records.forEach(r=>{if(r.kind==='person'&&r.fields&&!webPeople.has(r.sourceId+':'+r.title))webPeople.set(r.sourceId+':'+r.title,r.id);});
  const dateTime = v => v ? new Date(v).toLocaleString('ja-JP',{dateStyle:'medium',timeStyle:'short'}) : '不明';
  function personLink(r,name) { const id=webPeople.get(r.sourceId+':'+name); return id&&id!==r.id?`<button class="text-button person-link" data-open="r:${id}">${esc(name)}</button>`:esc(name); }
  function webBlocks(r,blocks) {
    return blocks.map(b=>{
      if(b.type==='p') return `<p>${esc(b.text)}</p>`;
      if(b.type==='list') return `<${b.ordered?'ol':'ul'}>${b.items.map(i=>`<li>${esc(i)}</li>`).join('')}</${b.ordered?'ol':'ul'}>`;
      if(b.type==='quote') return `<div class="web-quote">${b.caption?`<h4>${esc(b.caption)}</h4>`:''}${webBlocks(r,b.blocks)}</div>`;
      if(b.type==='image') return b.local?`<figure class="web-figure"><img src="${esc(b.local)}" alt="${esc(b.alt)}" loading="lazy"><figcaption>${esc(b.alt)}</figcaption></figure>`:`<p class="muted">画像「${esc(b.alt)}」は未取得です。</p>`;
      if(b.type==='table') {
        const [head,...body]=b.header?b.rows:[null,...b.rows];
        const nameCol=head?head.indexOf('名前'):(b.rows[0]?.length===3?1:-1);
        const off=b.header?1:0;
        const pics=(ri,ci)=>(b.images||[]).filter(m=>m.row===ri&&m.col===ci).map(m=>m.local?`<img class="web-cell-image" src="${esc(m.local)}" alt="${esc(m.alt)}" loading="lazy">`:'').join('');
        return `<div class="table-scroll"><table class="entity-table web-table">${head?`<thead><tr>${head.map(h=>`<th>${esc(h)}</th>`).join('')}</tr></thead>`:''}<tbody>${body.map((row,ri)=>`<tr>${row.map((cell,i)=>`<td>${pics(ri+off,i)}${i===nameCol?personLink(r,cell):esc(cell)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
      }
      return '';
    }).join('');
  }
  function summaryHtml(r) {
    const m=r.summary;
    if(!m) return '';
    const item=v=>{const it=typeof v==='string'?{name:v}:v;return `<li${it.note?' class="note"':''}><button class="sum-chip" data-cross="${esc(it.name)}">${esc(it.name)}</button>${it.note?`<small>${esc(it.note)}</small>`:''}</li>`;};
    const steps=list=>`<ol class="sum-steps">${list.map(st=>`<li class="${st.key?'key':''}">${st.year?`<span class="sum-year">${esc(st.year)}</span>`:''}<strong>${esc(st.text)}</strong>${st.note?`<p>${esc(st.note)}</p>`:''}</li>`).join('')}</ol>`;
    const who=[...(m.leaders||[]).map(p=>`<li><span class="sum-no">第${esc(p.no)}代</span><strong>${personLink(r,p.name)}</strong><small>${esc(p.role)}</small></li>`),...(m.people||[]).map(p=>`<li><strong><button class="text-button" data-cross="${esc(p.name)}">${esc(p.name)}</button></strong><small>${esc(p.role)}</small></li>`)];
    let html=`<div class="sum-head"><p class="eyebrow">図解要約 · ${esc(m.period)}</p><p class="sum-gist">${esc(m.gist)}</p></div>`;
    if(who.length) html+=`<ul class="sum-people" aria-label="主な人物">${who.join('')}</ul>`;
    if(m.tracks) html+=`<div class="sum-tracks">${m.tracks.map(t=>`<div class="sum-track"><p class="sum-label">${esc(t.label)}</p>${steps(t.steps)}</div>`).join('')}</div>`;
    if(m.tracks&&m.flow) html+='<p class="sum-merge">合流して</p>';
    if(m.flow) html+=steps(m.flow);
    if(m.facts) html+=`<dl class="sum-facts">${m.facts.map(f=>`<div><dt>${esc(f.label)}</dt><dd>${esc(f.value)}</dd></div>`).join('')}</dl>`;
    if(m.structure) html+=`<div class="sum-structure"><p class="sum-label">${esc(m.structure.title)}</p><div class="sum-groups${m.structure.flow?' flow':''}">${m.structure.groups.map(g=>`<section><h4>${esc(g.label)}</h4>${g.note?`<p>${esc(g.note)}</p>`:''}<ul class="sum-items">${g.items.map(item).join('')}</ul></section>`).join('')}</div></div>`;
    const changes=[['加わった事業・会社',m.gained],['手放した事業',m.lost]].filter(([,v])=>v?.length);
    if(changes.length) html+=`<div class="sum-changes">${changes.map(([label,list])=>`<section><h4>${label}<small>${num(list.length)}</small></h4><ul class="sum-items">${list.map(item).join('')}</ul></section>`).join('')}</div>`;
    const stale=r.summaryStale?'Wikiの本文が要約作成後に更新されています。要約は更新前の内容です。':'';
    return `<figure class="summary" aria-label="${esc(r.title)}の図解要約">${html}<figcaption class="muted">本文から作成した要約です。${stale}　名前を押すとアーカイブ全体を検索します。</figcaption></figure>`;
  }
  function webRecord(r,s) {
    let html=r.context?.length?`<div class="record-context">${r.context.map(c=>`<span>${esc(c)}</span>`).join('<span aria-hidden="true">›</span>')}</div>`:'';
    if(r.fields) html+='<dl class="entity-fields">'+r.fields.map(f=>`<div><dt>${esc(f.label)}</dt><dd>${f.label==='経歴'&&f.value.includes('→')?`<ol class="career-path">${f.value.split('→').map(step=>step.trim()).filter(Boolean).map(step=>`<li><button class="text-button" data-cross="${esc(step)}">${esc(step)}</button></li>`).join('')}</ol>`:esc(f.value)}</dd></div>`).join('')+'</dl>';
    html+=summaryHtml(r);
    if(r.blocks) html+=`<div class="web-article">${webBlocks(r,r.blocks)}</div>`;
    return html+`<p><a class="link" href="${esc(s.url)}" target="_blank" rel="noopener noreferrer">元のWikiページを開く ›</a></p>`;
  }
  const webSources = D.sources.filter(s=>s.format==='WEB'&&s.status==='imported');
  const compact = v => normal(v).replace(/[\s・]/g,'');
  function repTable(records) {
    for (const r of records) for (const b of r.blocks||[]) if (b.type==='table'&&b.header&&b.rows[0].includes('代')&&b.rows[0].includes('名前')) return {record:r,block:b};
    return null;
  }
  function relatedOf(s) {
    const keys=(s.keywords||[]).map(normal).filter(Boolean);
    if(!keys.length) return [];
    return D.records.filter(r=>r.sourceId!==s.id&&keys.some(k=>normal(r.title+' '+r.text).includes(k)));
  }
  function snippet(text,keys) {
    const flat=String(text).replace(/\s+/g,' ');
    const at=Math.max(0,...keys.map(k=>flat.normalize('NFKC').toLowerCase().indexOf(normal(k))).filter(i=>i>=0).slice(0,1));
    return (at>40?'…':'')+flat.slice(Math.max(0,at-40),at+90)+(flat.length>at+90?'…':'');
  }
  function orgChart(d,people) {
    const nodes=d.diagram.nodes, kids=new Map();
    for(const n of nodes){const k=n.parent||'';if(!kids.has(k))kids.set(k,[]);kids.get(k).push(n);}
    const bare=v=>compact(String(v).replace(/[（(]株[）)]/g,'').replace(/\s*[（(][A-Za-z&]+[）)]\s*$/,''));
    const heads=new Map();
    for(const r of people){const role=r.fields?.find(f=>f.label==='役職')?.value;if(!role)continue;for(const part of role.split(' / ')){const m=part.match(/^(.*?)\s*(社長|所長|館長|会長|頭取)$/);if(m)heads.set(bare(m[1]),{title:m[2],record:r});}}
    const head=n=>{const h=heads.get(bare(n.name));return h?`<span class="org-head">${esc(h.title)} <button class="text-button person-link" data-open="r:${h.record.id}">${esc(h.record.title)}</button></span>`:'';};
    const below=n=>{const out=[];const walk=x=>(kids.get(x.id)||[]).forEach(c=>{out.push(c);walk(c);});walk(n);return out;};
    const box=(n,cls='')=>`<div class="org-box${cls}"><strong>${esc(n.name)}</strong>${head(n)}</div>`;
    return (kids.get('')||[]).map(root=>{
      const first=kids.get(root.id)||[];
      return `<div class="org-chart">${box(root,' root')}<div class="org-row">${first.map(n=>box(n,(kids.get(n.id)||[]).length?' has-kids':'')).join('')}</div>${first.filter(n=>(kids.get(n.id)||[]).length).map(n=>`<div class="org-branch"><p class="org-branch-title">${esc(n.name)} の傘下 <small>${num((kids.get(n.id)||[]).length)}社・団体</small></p><div class="org-grid">${kids.get(n.id).map(c=>{const sub=below(c);return `<div class="org-card"><strong>${esc(c.name)}</strong>${head(c)}${sub.length?`<ul>${sub.map(x=>`<li>${esc(x.name)}</li>`).join('')}</ul>`:''}</div>`;}).join('')}</div></div>`).join('')}</div>`;
    }).join('');
  }
  function renderPage() {
    const s=sourceById.get(state.source);
    const records=D.records.filter(r=>r.sourceId===s.id);
    const chapters=records.filter(r=>r.kind!=='person');
    const people=records.filter(r=>r.kind==='person');
    const related=relatedOf(s);
    const diagrams=related.filter(r=>r.kind==='diagram');
    const others=related.filter(r=>r.kind!=='diagram');
    const overview=chapters[0]?.location==='冒頭'?chapters[0]:null;
    const body=chapters.filter(r=>r!==overview);
    const logo=overview?.blocks.find(b=>b.type==='image'&&b.local&&b.height>=b.width)||overview?.blocks.find(b=>b.type==='image'&&b.local);
    const lead=overview?.blocks.filter(b=>b.type==='p').map(b=>`<p>${esc(b.text)}</p>`).join('')||'';
    const reps=repTable(chapters);
    const history=chapters.filter(r=>r.kind==='history'&&r!==reps?.record);
    const col=(header,name)=>header.indexOf(name);
    let glance='';
    let timeline='';
    if(reps){
      const [header,...rows]=reps.block.rows;
      const [ni,ti,pi]=[col(header,'代'),col(header,'任期'),col(header,'名前')];
      const ai=header.findIndex((h,i)=>![ni,ti,pi].includes(i));
      const first=rows[0],last=rows[rows.length-1];
      glance=`<dl class="wiki-glance"><div><dt>現在のグループ代表</dt><dd>${personLink(reps.record,last[pi])}<span>第${esc(last[ni])}代・${esc(last[ti])}</span></dd></div><div><dt>初代</dt><dd>${personLink(reps.record,first[pi])}<span>${esc(first[ti])}</span></dd></div></dl>`;
      timeline=`<ol class="rep-timeline">${rows.map(row=>{
        const ch=history.find(h=>compact(h.text).includes(compact(row[pi])));
        return `<li><span class="rep-term">${esc(row[ti])}</span><div class="rep-body"><span class="rep-no">第${esc(row[ni])}代</span><strong>${personLink(reps.record,row[pi])}</strong>${ai>=0&&row[ai]?`<p>${esc(row[ai])}</p>`:''}${ch?`<button class="text-button" data-jump="w-${ch.id}">社史「${esc(ch.title)}」で読む ›</button>`:''}</div></li>`;}).join('')}</ol>`;
    }
    const orgHtml=diagrams.length?`<section class="wiki-section" id="w-org"><p class="eyebrow">他の資料から</p><h2>組織図</h2><p class="muted">${diagrams.map(d=>esc(sourceById.get(d.sourceId).name)).join('、')} のSmartArtから読み取った親子関係です。社長・所長名は、このWikiページの経営者表と会社名が一致したものを表示しています。</p>${diagrams.map(d=>`${orgChart(d,people)}<button class="link wiki-open" data-open="r:${d.id}">組織図の出典を見る ›</button>`).join('')}</section>`:'';
    // The order on the page: the Wiki's sections, the org chart after the last organisation section, and the
    // executives' table (経営者) right after the org chart, before the history (作者、2026-12-09).
    const execs=orgHtml?body.find(r=>r.kind==='organization'&&r.title==='経営者'):null;
    const rest=body.filter(r=>r!==execs);
    const lastOrg=rest.reduce((at,r,i)=>r.kind==='organization'?i:at,-1);
    const items=orgHtml&&lastOrg<0?[...rest.map(r=>({r})),{org:true},...(execs?[{r:execs}]:[])]:rest.flatMap((r,i)=>orgHtml&&i===lastOrg?[{r},{org:true},...(execs?[{r:execs}]:[])]:[{r}]);
    const sectionHtml=r=>{
      const parent=r.context.length>2?r.context[r.context.length-2]:'';
      const content=r===reps?.record?timeline:webBlocks(r,r.blocks);
      return `<section class="wiki-section${r.context.length>2?' sub':''}" id="w-${r.id}">${parent?`<p class="eyebrow">${esc(parent)}</p>`:''}<h2>${esc(r.title)}</h2>${summaryHtml(r)}<div class="web-article">${content}</div><button class="link wiki-open" data-open="r:${r.id}">この節を単独で開く・保存する ›</button></section>`;
    };
    const groups=new Map();
    for(const r of others){const k=r.kind||'document';if(!groups.has(k))groups.set(k,[]);groups.get(k).push(r);}
    const keys=s.keywords||[];
    const relatedHtml=others.length?`<section class="wiki-section" id="w-related"><p class="eyebrow">ほかの資料から</p><h2>他の資料に出てくる${esc(keys.join('・'))}</h2><p class="muted">ほかの資料で「${keys.map(esc).join('」「')}」を含む項目です。</p>${[...groups].map(([kind,list])=>`<h3>${esc(X.labels[kind]||X.labels.document)}<small>${num(list.length)}</small></h3><div class="wiki-related">${list.map(r=>`<button data-open="r:${r.id}"><strong>${esc(r.title.split('\n')[0])}</strong><span>${esc(snippet(r.text,keys))}</span><small>${esc(sourceById.get(r.sourceId).name)}</small></button>`).join('')}</div>`).join('')}</section>`:'';
    const toc=[...items.map(({r,org})=>org?'<li class="sub"><button data-jump="w-org">組織図</button></li>':`<li class="${r.context.length>2?'sub':''}"><button data-jump="w-${r.id}">${esc(r.title)}</button></li>`),...(others.length?[`<li><button data-jump="w-related">他の資料に出てくる${esc(keys.join('・'))}</button></li>`]:[])].join('');
    const names=new Set(people.map(p=>p.title));
    $('page-view').innerHTML=`<header class="wiki-hero"><div><p class="eyebrow">Wikiページ · ${esc(catById.get(s.category))}</p><h1 class="page-title">${esc(s.name)}</h1><div class="wiki-lead">${lead}</div>${glance}<p class="muted wiki-meta">Wikiの最終更新 ${esc(s.lastModified||'不明')} · 取り込み ${esc(dateTime(s.fetchedAt))} · <a class="link" href="${esc(s.url)}" target="_blank" rel="noopener noreferrer">元のWikiページ ›</a></p></div>${logo?`<figure class="wiki-logo"><img src="${esc(logo.local)}" alt="${esc(s.name)}のロゴ（${esc(logo.alt)}）"></figure>`:''}</header>
      <div class="stats wiki-stats">${[[body.length,'節'],[names.size,'登場する人物'],[reps?reps.block.rows.length-1:0,'代のグループ代表'],[related.length,'他資料の関連項目']].filter(([n])=>n).map(([n,t])=>`<div class="stat"><strong>${num(n)}</strong><span>${t}</span></div>`).join('')}</div>
      <div class="wiki-layout"><nav class="wiki-toc" aria-label="目次"><p class="eyebrow">目次</p><ol>${toc}</ol></nav><article class="wiki-body">${items.map(({r,org})=>org?orgHtml:sectionHtml(r)).join('')}${relatedHtml}</article></div>`;
    if(state.anchor) requestAnimationFrame(()=>document.getElementById('w-'+state.anchor)?.scrollIntoView({block:'start'}));
  }
  // Squarified treemap: the archive's make-up by field, as large blocks of color.
  function squarify(items,x,y,w,h){
    const out=[];let rest=[...items];
    const total=rest.reduce((a,i)=>a+i.value,0);const scale=w*h/total;
    rest=rest.map(i=>({...i,area:i.value*scale}));
    const worst=(row,side)=>{const s=row.reduce((a,i)=>a+i.area,0);return Math.max(...row.map(i=>Math.max(side*side*i.area/(s*s),(s*s)/(side*side*i.area))));};
    while(rest.length){
      const side=Math.min(w,h);let row=[rest[0]];let i=1;
      while(i<rest.length&&worst([...row,rest[i]],side)<=worst(row,side)){row.push(rest[i]);i++;}
      const s=row.reduce((a,r)=>a+r.area,0);
      if(w>=h){const cw=s/h;let cy=y;for(const r of row){const ch=r.area/cw;out.push({...r,x,y:cy,w:cw,h:ch});cy+=ch;}x+=cw;w-=cw;}
      else{const ch=s/w;let cx=x;for(const r of row){const cw=r.area/ch;out.push({...r,x:cx,y,w:cw,h:ch});cx+=cw;}y+=ch;h-=ch;}
      rest=rest.slice(i);
    }
    return out;
  }
  function mapPreview(){
    // On the home page the subway is drawn in black and greys (the author, 2026-12-09); map.html keeps its colors.
    const m=D.mapPreview;if(!m)return '';
    const pts=m.lines.flatMap(l=>l.path);const xs=pts.map(p=>p[0]),ys=pts.map(p=>p[1]);
    const [x0,y0,x1,y1]=[Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)];
    // Line colors come from the workbook (data), not from the design palette.
    return `<svg class="unit-art map-art" viewBox="${x0-1} ${y0-1} ${x1-x0+2} ${y1-y0+2}" aria-hidden="true">${m.lines.map((l,i)=>`<polyline class="draw" style="--i:${i}" points="${l.path.map(p=>p.join(',')).join(' ')}"/>`).join('')}${m.stations.map(p=>`<circle cx="${p[0]}" cy="${p[1]}" r=".28"/>`).join('')}</svg>`;
  }
  function floorsArt(b){
    const n=b.rows.length;const cols=b.columns.length;
    const span=i=>{const top=b.rows.findIndex(r=>r.cells[i]);const bottom=n-1-[...b.rows].reverse().findIndex(r=>r.cells[i]);return [top,bottom];};
    const ground=b.rows.findIndex(r=>r.floor<0);
    return `<svg class="unit-art floors-art" viewBox="0 0 ${cols*12+2} ${n+2}" preserveAspectRatio="none" aria-hidden="true">${b.columns.map((_,i)=>{const [t,bt]=span(i);return `<rect class="grow" style="--i:${i}" x="${i*12+2}" y="${t+1}" width="9" height="${bt-t+1}"/>`;}).join('')}<line x1="0" x2="${cols*12+2}" y1="${ground+1}" y2="${ground+1}"/></svg>`;
  }
  function matrixArt(b){
    const rows=b.rows.slice(0,60);
    return `<svg class="unit-art matrix-art" viewBox="0 0 ${b.columns.length*4} ${rows.length*1.6}" preserveAspectRatio="none" aria-hidden="true">${rows.map((r,y)=>r.cells.map((c,x)=>c?`<rect style="--i:${x}" x="${x*4+.3}" y="${y*1.6+.2}" width="3.4" height="1.2"/>`:'').join('')).join('')}</svg>`;
  }
  function treeArt(b){
    const kids=new Map();const ids=new Set(b.nodes.map(n=>n.id));for(const n of b.nodes){const k=ids.has(n.parent)?n.parent:'';if(!kids.has(k))kids.set(k,[]);kids.get(k).push(n);}
    const out=[];let row=0;const walk=(id,d)=>{for(const n of kids.get(id)||[]){if(row>34)return;out.push(`<rect style="--i:${d}" x="${d*6}" y="${row*3}" width="${Math.max(6,Math.min(40,n.name.length*2.2))}" height="2"/>`);row++;walk(n.id,d+1);}};walk('',0);
    return `<svg class="unit-art tree-art" viewBox="0 0 70 ${row*3}" preserveAspectRatio="xMinYMin meet" aria-hidden="true">${out.join('')}</svg>`;
  }
  function unitTile({cls,field,href,data,eyebrow,title,text,art}){
    const tag=href?'a':'button';
    return `<${tag} class="unit ${cls} reveal" style="${FIELD(field)}" ${href?`href="${href}"`:data}><span class="unit-text"><span class="unit-eyebrow">${esc(eyebrow)}</span><strong>${esc(title)}</strong><span>${esc(text)}</span></span>${art}</${tag}>`;
  }
  // The wiki pages on the home page: the page with its own menu entry large, the rest as an index.
  function wikiFacts(s){
    const recs=D.records.filter(r=>r.sourceId===s.id);
    const chapters=recs.filter(r=>r.kind!=='person');
    const overview=chapters[0]?.location==='冒頭'?chapters[0]:null;
    const heads=[...new Set(chapters.filter(r=>r!==overview).map(r=>r.title.split('\n')[0]))];
    const p=(overview?.blocks||[]).find(b=>b.type==='p'&&b.text.trim());
    const flat=p?p.text.replace(/\n+/g,'').replace(/\s+/g,' ').replace(/[\[\]]/g,'').trim():'';
    const lead=flat?(flat.match(/^.+?。/)?.[0]||flat):'';
    const logo=(overview?.blocks||[]).find(b=>b.type==='image'&&b.local);
    const m=String(s.lastModified||'').match(/^(\d{4})-(\d{2})/);
    return {chapters:chapters.length-(overview?1:0),people:recs.filter(r=>r.kind==='person').length,heads,lead,logo,reps:repTable(chapters),updated:m?`${m[1]}年${Number(m[2])}月`:''};
  }
  function renderWikiHome(){
    const pages=webSources.map(s=>({s,f:wikiFacts(s)}));
    const feature=pages.find(p=>p.s.nav)||pages[0];
    $('wiki-intro').textContent=`wikiwiki.jp に書いたラテンミトランの${num(pages.length)}ページを、取り込んだ時点の本文・表・画像のまま読めます。`;
    if(!feature){$('wiki-feature').innerHTML='';$('wiki-pages').innerHTML='';return;}
    const {s,f}=feature;
    const figures=[[f.chapters,'節'],[f.people,'登場する人物'],[f.reps?f.reps.block.rows.length-1:0,'代のグループ代表']].filter(([n])=>n);
    $('wiki-feature').innerHTML=`<button class="wiki-feature reveal" data-wiki="${s.id}" style="${FIELD(s.category)}"><span class="wiki-feature-shape" aria-hidden="true"></span><span class="wiki-feature-head"><span class="unit-eyebrow">Wikiページ · ${esc(catById.get(s.category))}${f.updated?` · ${f.updated}更新`:''}</span><strong>${esc(s.name)}</strong>${f.lead?`<span class="wiki-feature-lead">${esc(f.lead)}</span>`:''}</span>${f.logo?`<img class="wiki-feature-logo" src="${esc(f.logo.local)}" alt="">`:''}<span class="wiki-feature-figures">${figures.map(([n,t])=>`<span class="stat"><strong>${num(n)}</strong><span>${t}</span></span>`).join('')}</span><span class="wiki-feature-heads">${f.heads.slice(0,8).map(h=>`<span>${esc(h)}</span>`).join('')}</span><span class="wiki-feature-open">ページを開く ›</span></button>`;
    const rest=pages.filter(p=>p!==feature).sort((a,b)=>b.s.count-a.s.count);
    $('wiki-pages').innerHTML=rest.map(({s,f},i)=>{
      const text=f.lead||f.heads.slice(0,4).join('、')+(f.heads.length>4?' など':'');
      const meta=[f.chapters&&`${num(f.chapters)}節`,f.people&&`人物${num(f.people)}人`,f.updated&&`${f.updated}更新`].filter(Boolean).join(' · ');
      return `<li class="reveal" style="${FIELD(s.category)};--i:${i}"><button data-wiki="${s.id}"><span class="wiki-page-mark" aria-hidden="true"></span><span class="wiki-page-text"><strong>${esc(s.name.replace(/\u3000/g,' '))}</strong><span>${esc(text)}</span><small>${esc(catById.get(s.category))} · ${meta}</small></span></button></li>`;
    }).join('');
  }
  function renderHome() {
    const imagesCount=D.sources.filter(s=>['PNG','JPG','JPEG','SVG'].includes(s.format)).length;
    // The country itself behind the title: the states traced from the hand-drawn national map (scripts/nation_map.py).
    const outline=blocks.find(b=>b.type==='nationmap'), country=$('hero-country');
    if(outline){const [x,y,w,h]=outline.viewBox;country.setAttribute('viewBox',`${x} ${y} ${w} ${h}`);country.style.aspectRatio=`${w} / ${h}`;country.innerHTML=outline.areas.map(a=>`<path d="${a.d}"/>`).join('');}
    else country.remove();
    $('stats').innerHTML = [[themes.length,'テーマ'],[blocks.length,'まとまり'],[webSources.length,'Wikiページ'],[D.records.length,'検索項目']].map(([n,t])=>`<div class="stat"><strong>${num(n)}</strong><span>${t}</span></div>`).join('');
    // Tile area: how many whole blocks (tables, maps, slides …) each field holds.
    const cats=D.categories.map(c=>({id:c.id,name:c.name,value:blocks.filter(b=>b.category===c.id).length,items:D.records.filter(r=>r.category===c.id).length})).filter(c=>c.value).sort((a,b)=>b.value-a.value);
    // A floor on the tile size keeps the smallest field readable; the label gives the true numbers.
    const least=cats.reduce((a,c)=>a+c.value,0)*0.07;
    const tiles=squarify(cats.map(c=>({...c,value:Math.max(c.value,least)})),0,0,100,100);
    $('mosaic').innerHTML=tiles.map((t,i)=>`<button class="tile${t.w*t.h<900||t.w<22?' small':''}" data-topic="${t.id}" style="${FIELD(t.id)};left:${t.x}%;top:${t.y}%;width:${t.w}%;height:${t.h}%;--i:${i}"><span class="tile-shape" aria-hidden="true"></span><strong>${esc(t.name)}</strong><span>${num(themes.filter(x=>x.category===t.id).length)}のテーマ · ${num(blocks.filter(b=>b.category===t.id).length)}のまとまり</span></button>`).join('');
    const find=(type,pick=list=>list[0])=>pick(blocks.filter(b=>b.type===type));
    const nation=find('nationmap'),floors=find('floors'),matrix=find('matrix'),tree=find('tree',list=>list.sort((a,b)=>b.nodes.length-a.nodes.length)[0]),slides=find('slides',list=>list.find(b=>b.theme==='region')||list[0]);
    const start=[];
    const lmi=webSources.find(s=>s.nav);
    if(lmi){const f=wikiFacts(lmi);start.push(unitTile({cls:'start-lmi',field:lmi.category,data:`data-wiki="${lmi.id}"`,eyebrow:'Wiki · いちばんまとまった記事',title:lmi.name,text:f.lead,art:`<span class="start-lmi-art">${f.logo?`<img class="start-logo" src="${esc(f.logo.local)}" alt="">`:''}<span class="start-figures">${[[f.chapters,'節'],[f.people,'登場する人物']].filter(([n])=>n).map(([n,t])=>`<span class="stat"><strong>${num(n)}</strong><span>${t}</span></span>`).join('')}</span></span>`}));}
    if(D.mapPreview)start.push(unitTile({cls:'unit-map start-map',field:'places',href:'./map.html',eyebrow:'LM市内地図',title:'ラテンミクレンの街',text:`地下鉄${num(D.mapPreview.lines.length)}路線、駅${num(D.mapPreview.counts.station)}、ビル${num(D.mapPreview.counts.building)}。セルの塗りで描かれた地図をそのまま。`,art:mapPreview()}));
    if(nation){const named=nation.areas.filter(a=>a.name);const [x,y,w,h]=nation.viewBox;start.push(unitTile({cls:'unit-nation start-nation',field:'government',data:`data-theme="${nation.theme}" data-anchor="${nation.id}"`,eyebrow:'国の地図',title:'州と都市',text:`${num(named.length)}の州・区域と${num(nation.places.length)}の都市。州を押すとその州のことが出ます。`,art:`<svg class="unit-art nation-art" viewBox="${x} ${y} ${w} ${h}" aria-hidden="true">${nation.areas.map((a,i)=>`<path style="--i:${i}" d="${a.d}"/>`).join('')}</svg>`}));}
    const cs=D.careerStats;
    if(careers.length)start.push(unitTile({cls:'start-people',field:'people',data:'data-view="people"',eyebrow:'人物',title:'人物経歴',text:`${num(careers.length)}人の学びと仕事を、年表で読む。${cs?`学歴・職歴の記述${num(cs.entries)}件。`:''}`,art:cs?.decades?.length?(()=>{const top=Math.max(...cs.decades.map(d=>d.entries));return `<svg class="unit-art people-art" viewBox="0 0 ${cs.decades.length*4} 40" preserveAspectRatio="none" aria-hidden="true">${cs.decades.map((d,i)=>`<rect style="--i:${i}" x="${i*4+0.5}" y="${40-Math.max(1,d.entries/top*40)}" width="3" height="${Math.max(1,d.entries/top*40)}"/>`).join('')}</svg>`;})():''}));
    $('start-cards').innerHTML=start.join('');
    const units=[];
    if(floors)units.push(unitTile({cls:'unit-floors',field:'economy',data:`data-theme="${floors.theme}" data-anchor="${floors.id}"`,eyebrow:themeById.get(floors.theme).title,title:'フロア表',text:`${num(floors.columns.length)}棟のビルを、共通の階でそろえて。`,art:floorsArt(floors)}));
    if(matrix)units.push(unitTile({cls:'unit-matrix',field:'education',data:`data-theme="${matrix.theme}" data-anchor="${matrix.id}"`,eyebrow:themeById.get(matrix.theme).title,title:matrix.title,text:`${matrix.columns[0]}〜${matrix.columns[matrix.columns.length-1]}、${num(matrix.records.length)}科目。`,art:matrixArt(matrix)}));
    if(tree)units.push(unitTile({cls:'unit-tree',field:'society',data:`data-theme="${tree.theme}" data-anchor="${tree.id}"`,eyebrow:themeById.get(tree.theme).title,title:tree.title,text:`${num(tree.nodes.length)}の組織を階層で。`,art:treeArt(tree)}));
    if(slides)units.push(unitTile({cls:'unit-slides',field:'people',data:`data-theme="${slides.theme}" data-anchor="${slides.id}"`,eyebrow:themeById.get(slides.theme).title,title:slides.title,text:'図形で描かれたスライドを、配置のまま。',art:`<img class="unit-art" src="${esc(slides.slides[0].src)}" alt="">`}));
    $('units').innerHTML=units.join('');
    renderWikiHome();
    $('country-band').innerHTML=countryBand();$('country-band').hidden=!D.country;
    const mainCats = D.categories.filter(c => c.id !== 'other').sort((a,b)=>blocks.filter(x=>x.category===b.id).length-blocks.filter(x=>x.category===a.id).length);
    $('category-grid').innerHTML = mainCats.map((c,i)=>{const ts=themes.filter(t=>t.category===c.id);const bl=blocks.filter(b=>b.category===c.id);return `<button class="field reveal" data-topic="${c.id}" style="${FIELD(c.id)}"><span class="field-shape" aria-hidden="true"></span><span class="field-head"><span class="field-count">${num(ts.length)}<small>テーマ</small></span><strong>${esc(c.name)}</strong><span>${descriptions[c.id]}</span></span><span class="field-sources">${ts.map(t=>`<span>${esc(t.title)}</span>`).join('')}</span></button>`;}).join('');
    $('theme-index').innerHTML = mainCats.map(c=>{const ts=themes.filter(t=>t.category===c.id);return ts.length?`<div class="theme-index-group" style="${FIELD(c.id)}"><h3>${esc(c.name)}</h3><ol>${ts.map(t=>`<li><button data-theme="${t.id}"><strong>${esc(t.title)}</strong><span>${esc(t.lead)}</span></button></li>`).join('')}</ol></div>`:'';}).join('');
    const online = D.sources.filter(s=>s.status==='online').length;
    $('import-notice').innerHTML = `${num(D.sources.filter(s=>s.status==='imported').length)}資料から${num(D.records.length)}項目を収録しています（同じ対象の重複を含みます）。${online?`${num(online)}件はOneDrive上にだけあり、資料名だけを登録しています。`:''} <button class="text-button" data-about>収録範囲と更新方法 ›</button>`;
    reveal();
  }
  function selectArea(b,id){
    const root=document.getElementById('nm-'+b.id);if(!root)return;
    root.querySelectorAll('.nm-area[data-area]').forEach(p=>p.classList.toggle('selected',p.dataset.area===id));
    root.classList.toggle('has-selection',!!id);
    root.querySelector('.nm-panel').innerHTML=B.nationPanel(b,id);
  }
  // Sections ease in as they scroll into view (instant when reduced motion is preferred).
  let observer;
  function reveal(){
    if(!('IntersectionObserver' in window)){document.querySelectorAll('.reveal').forEach(el=>el.classList.add('in'));return;}
    observer??=new IntersectionObserver(entries=>entries.forEach(e=>{if(e.isIntersecting){e.target.classList.add('in');observer.unobserve(e.target);}}),{rootMargin:'0px 0px -8% 0px'});
    // Whatever is already on screen shows at once; the observer only handles what is scrolled to later.
    document.querySelectorAll('.reveal:not(.in)').forEach(el=>{const r=el.getBoundingClientRect();if(r.height&&r.top<innerHeight&&r.bottom>0)el.classList.add('in');else observer.observe(el);});
  }
  // A block: heading, what it is, and the whole table, grid, tree, slides or pages.
  function blockHtml(b){
    const s=sourceById.get(b.sourceId);
    if(b.type==='wiki'){const f=wikiFacts(s);const meta=[f.chapters&&`${num(f.chapters)}節`,f.people&&`人物${num(f.people)}人`,f.updated&&`${f.updated}更新`].filter(Boolean).join(' · ');
      return `<article class="block kind-wiki" id="b-${b.id}"><button class="wiki-link" data-wiki="${s.id}"><span class="eyebrow">Wikiページ</span><strong>${esc(s.name.replace(/\u3000/g,' '))}</strong>${f.lead?`<span>${esc(f.lead)}</span>`:''}<small>${esc(meta)}</small><span class="link">読む ›</span></button></article>`;}
    const sheet=b.sheetId?X.href(b.sheetId):'';
    const where=B.TYPE[b.type];
    const body=B.render(b,{open:expanded.has(b.id),sheetHref:sheet,wikiAction:`<button class="button-primary" data-wiki="${s.id}">Wikiページを開く ›</button>`});
    return `<article class="block kind-${b.type}" id="b-${b.id}"><header class="block-head"><div><p class="eyebrow">${esc(where)}</p><h3>${esc(b.title)}</h3><p class="block-origin">出典 ${esc(originOf(b))}</p>${b.note?`<p class="block-note">${esc(b.note)}</p>`:''}</div><div class="block-actions"><span class="block-size">${num(B.size(b))}${B.unit(b)}</span>${['wiki','gallery','pages','model'].includes(b.type)?'':`<button class="text-button" data-md="${b.id}">Markdownでコピー</button>`}${sheet&&b.type!=='places'&&b.type!=='layout'?`<a class="link" href="${sheet}">元シート ›</a>`:''}</div></header><div class="block-body">${body}</div></article>`;
  }
  // ピックアップ: four careers of different kinds, first on the people pages (scripts/pickups.py).
  function pickupsHtml(){
    const picks=D.pickups||[]; if(!picks.length) return '';
    return `<section class="pickups" aria-labelledby="pickups-title"><div class="pickups-head"><h3 id="pickups-title">ピックアップ</h3><p>${esc(picks.map(p=>p.label.replace(/人材$/,'')).join('、'))}。まったく違う道を歩んだ${num(picks.length)}人です。</p></div><ol class="pickup-list">${picks.map((p,i)=>`<li class="pickup" style="${FIELD(p.field)};--i:${i}"><button data-open="r:${p.record}"><span class="pickup-shape" aria-hidden="true"></span><span class="pickup-label">${esc(p.label)}</span><strong>${esc(p.name)}</strong><span class="pickup-lead">${esc(p.lead)}</span><ol class="pickup-steps">${p.steps.map(s=>`<li><span>${esc(s.years)}</span>${esc(s.text)}</li>`).join('')}</ol><small>${esc(p.span)} · 学歴と職歴${num(p.entries)}件 · 年表を見る ›</small></button></li>`).join('')}</ol></section>`;
  }
  // 経済・企業: the overview and the companies, each joined across the sources (scripts/companies.py).
  const openAttr=o=>!o?'':o.record?`data-open="r:${o.record}"`:o.wiki?`data-wiki="${o.wiki}" data-anchor="${o.anchor||''}"`:`data-theme="${o.theme}" data-anchor="${o.anchor||''}"`;
  function companyTag(g){
    const label=esc(g.label);
    if(g.map) return `<a class="chip" href="./map.html#place=${encodeURIComponent(g.map)}">${label} ›</a>`;
    if(g.people) return `<button class="chip" data-people="${esc(g.people)}">${label}</button>`;
    if(g.record) return `<button class="chip" data-open="r:${g.record}">${label}</button>`;
    if(g.open) return `<button class="chip" ${openAttr(g.open)}>${label}</button>`;
    return `<span class="chip">${label}</span>`;
  }
  function companiesHtml(){
    const C=D.companies; if(!C||!C.list.length) return '';
    const o=C.overview, page=sourceById.get(o.source), byId=new Map(C.list.map(c=>[c.id,c]));
    const logo=c=>`<span class="company-logo">${c.logo?`<img src="${esc(c.logo)}" alt="" loading="lazy">`:`<span aria-hidden="true">${esc([...c.name][0])}</span>`}</span>`;
    const card=c=>`<li class="company"><button class="company-main" ${openAttr(c.open)}>${logo(c)}<strong>${esc(c.name)}</strong>${c.aliases.length?`<span class="company-aka">${esc(c.aliases[0])}</span>`:''}${c.industry?`<span class="company-industry">${esc(c.industry)}</span>`:''}</button><div class="company-tags">${c.tags.map(companyTag).join('')}</div></li>`;
    const tierTotal=o.tiers.reduce((a,t)=>a+t.count,0);
    const overview=`<section class="econ-overview" aria-labelledby="econ-overview-title"><div class="econ-overview-text"><h2 id="econ-overview-title">概観</h2>${o.lead?`<p class="econ-lead">${esc(o.lead)}</p><p class="econ-cite">Wiki「${esc(page?.name||'')}」概要より <button class="link" data-wiki="${o.source}" data-anchor="">続きと分類の表を読む ›</button></p>`:''}
      <dl class="econ-stats"><div><dt>資料に名前の出てくる企業・法人</dt><dd>${num(o.count)}</dd></div>${tierTotal?`<div><dt>Wikiの分類表に載る企業・法人</dt><dd>${num(tierTotal)}<small>${o.tiers.map(t=>`${esc(t.label)} ${num(t.count)}`).join(' · ')}</small></dd></div>`:''}<div><dt>ロゴのある企業</dt><dd>${num(o.logos)}</dd></div></dl></div>
      <div class="econ-leaders">${o.leaders.map(l=>`<div class="econ-leader"><h3>${esc(l.title)}</h3><ol>${l.top.map(t=>`<li><span class="econ-rank">${t.rank}</span><span><strong>${esc(t.name)}</strong><small>${esc(t.value)}</small></span></li>`).join('')}</ol><button class="link" data-wiki="${l.wiki}" data-anchor="${l.record}">順位表を見る ›</button></div>`).join('')}</div></section>`;
    const featured=`<section class="companies-featured" aria-labelledby="companies-title"><div class="section-heading"><h2 id="companies-title">主な企業</h2><p>Wikiページ、分類、ランキング、ロゴ、市内地図、人物経歴。アーカイブの中で多くの資料につながる企業です。下の印を押すと、その資料を開きます。</p></div><ol class="company-list">${C.featured.map(id=>card(byId.get(id))).join('')}</ol></section>`;
    const index=`<details class="company-index"><summary>すべての企業・法人 <small>${num(C.list.length)}</small></summary><p class="muted">ランキング・分類表・プロフィール・ロゴなどに名前の出てくるものを、同じ企業ごとにまとめています。つながる資料の多い順。</p><label class="search-field company-filter"><svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><circle cx="10.5" cy="10.5" r="6.5"/><path d="m15.5 15.5 5 5"/></svg><input id="company-filter" type="search" aria-label="企業を名前で絞り込む" placeholder="名前・業種で絞り込む"></label>
      <ul class="company-rows">${C.list.map(c=>`<li data-name="${esc(normal([c.name,...c.aliases,c.industry].join(' ')))}"><button class="company-row-name" ${openAttr(c.open)}><strong>${esc(c.name)}</strong>${c.industry?`<small>${esc(c.industry)}</small>`:''}</button><div class="company-tags">${c.tags.map(companyTag).join('')}</div></li>`).join('')}</ul></details>`;
    return overview+featured+index;
  }
  // Figures over every career in the 人物の経歴 theme (computed at import: scripts/careers.py).
  function careerStatsHtml(){
    const c=D.careerStats; if(!c) return '';
    const bars=(rows,key,label)=>{const top=Math.max(...rows.map(r=>r[key]));return `<ol class="stat-bars">${rows.map(r=>`<li><span class="stat-bar-label">${esc(r[label])}</span><span class="stat-bar-track"><span class="stat-bar" style="width:${(r[key]/top*100).toFixed(1)}%"></span></span><span class="stat-bar-value">${num(r[key])}人</span></li>`).join('')}</ol>`;};
    const top=Math.max(...c.decades.map(d=>d.entries));const peak=c.decades.find(d=>d.entries===top);
    const first=c.decades[0],last=c.decades[c.decades.length-1];
    const columns=`<div class="stat-columns" role="img" aria-label="経歴の記述が始まる年代の分布。最多は${peak.decade}年代の${num(peak.entries)}件">${c.decades.map(d=>`<span class="stat-column" tabindex="0" data-tip="${d.decade}年代 · ${num(d.entries)}件" style="height:${Math.max(1,d.entries/top*100).toFixed(1)}%"></span>`).join('')}</div><div class="stat-axis"><span>${first.decade}年代</span><span>${peak.decade}年代に最多（${num(peak.entries)}件）</span><span>${last.decade}年代</span></div>`;
    const table=`<details class="stat-table"><summary>表で見る</summary><table><thead><tr><th>年代</th><th>記述</th></tr></thead><tbody>${c.decades.map(d=>`<tr><td>${d.decade}年代</td><td>${num(d.entries)}件</td></tr>`).join('')}</tbody></table></details>`;
    return `<section class="career-stats" style="${FIELD('people')}" aria-labelledby="career-stats-title">
      <h3 id="career-stats-title">経歴の全体</h3>
      <p class="career-stats-lead">${c.sources.map(id=>esc(sourceById.get(id)?.name||'')).join('、')}に載る${num(c.people)}人の経歴をまとめた数字です。</p>
      <div class="career-figures"><div class="stat"><strong>${num(c.people)}</strong><span>人</span></div><div class="stat"><strong>${num(c.entries)}</strong><span>件の学歴・職歴の記述</span></div>${c.medianSpan!=null?`<div class="stat"><strong>${num(c.medianSpan)}年</strong><span>最初と最後の年の差（中央値）</span></div>`:''}<div class="stat"><strong>${num(c.ipPeople)}</strong><span>人がIP学位を持つ</span></div></div>
      <div class="career-charts"><div class="career-chart career-chart-wide"><h4>記述が始まる年代</h4>${columns}${table}</div>
      <div class="career-chart"><h4>最終学歴の段階</h4>${bars(c.levels,'people','label')}</div>
      <div class="career-chart"><h4>経歴によく出てくる組織</h4>${bars(c.organisations,'people','name')}<p class="stat-note">各記述の先頭にある組織名を数え、一人を一回とします。</p></div></div>
    </section>`;
  }
  // The country at a glance: short facts checked against the wiki page at build time.
  function countryHtml(){
    const c=D.country; if(!c||!c.facts.length) return '';
    const page=sourceById.get(c.source);
    return `<section class="country-facts reveal" aria-labelledby="country-facts-title"><div class="country-facts-head"><h3 id="country-facts-title">国の基本</h3><p>Wiki「${esc(page.name)}」の各節を短くまとめたものです。項目を押すと、その節を開きます。</p></div><dl class="country-grid">${c.facts.map(f=>`<div class="country-fact${f.label==='州'?' wide':f.label==='国号'?' full':''}"><dt>${esc(f.label)}</dt><dd><button data-wiki="${c.source}" data-anchor="${f.section==='冒頭'?'':f.record}"><strong>${esc(f.value)}</strong><span>${esc(f.detail)}</span><small>節「${esc(f.section)}」</small></button></dd></div>`).join('')}</dl></section>`;
  }
  function countryBand(){
    const c=D.country; if(!c||!c.facts.length) return '';
    // 時代 is the author's word (2026-12-09), not a wiki fact: it is written here, not in country_profile.py.
    const pick=['位置','政体','首都','州','議会'].map(l=>c.facts.find(f=>f.label===l)).filter(Boolean);
    return `<div class="country-band-inner" style="${FIELD('government')}"><span class="country-band-shape" aria-hidden="true"></span><div class="country-band-title"><span class="unit-eyebrow">国の基本</span><strong>${esc(c.short||c.name)}</strong></div><dl class="country-band-facts"><div><dt>時代</dt><dd>現代</dd></div>${pick.map(f=>`<div><dt>${esc(f.label)}</dt><dd>${esc(f.value)}</dd></div>`).join('')}</dl><button class="country-band-open" data-theme="country">国の概要を見る ›</button></div>`;
  }
  // The menus of the top bar: fields and their themes, the maps, the wiki pages (LMI first and large).
  let openMenuKey='';
  function menuHtml(key){
    if(key==='fields'){
      const cats=D.categories.filter(c=>c.id!=='other'&&themes.some(t=>t.category===c.id)).sort((a,b)=>blocks.filter(x=>x.category===b.id).length-blocks.filter(x=>x.category===a.id).length);
      return `<div class="menu-fields">${cats.map(c=>`<div class="menu-field" style="${FIELD(c.id)}"><button class="menu-field-head" data-topic="${c.id}">${esc(c.name)}</button><ul>${themes.filter(t=>t.category===c.id).map(t=>`<li><button data-theme="${t.id}">${esc(t.title)}</button></li>`).join('')}</ul></div>`).join('')}</div>`;
    }
    if(key==='maps'){
      const nation=blocks.find(b=>b.type==='nationmap');
      const items=[
        nation&&{attrs:`data-theme="${nation.theme}" data-anchor="${nation.id}"`,title:'国の地図',text:'州と都市。州を押すとその州のことが出ます。'},
        D.mapPreview&&{href:'./map.html',title:'LM市内地図',text:'地下鉄の路線、駅、ビルと施設。'},
        D.mapPreview&&{href:'./map.html#view=diagram',title:'地下鉄の路線図',text:'駅を等間隔に並べた路線図。'},
        ...['placenames','region','campus'].map(id=>themeById.get(id)).filter(Boolean).map(t=>({attrs:`data-theme="${t.id}"`,title:t.title,text:t.lead})),
      ].filter(Boolean);
      return `<ul class="menu-list">${items.map(i=>`<li>${i.href?`<a href="${i.href}">`:`<button ${i.attrs}>`}<strong>${esc(i.title)}</strong><span>${esc(i.text)}</span>${i.href?'</a>':'</button>'}</li>`).join('')}</ul>`;
    }
    const pages=webSources.map(s=>({s,f:wikiFacts(s)}));
    const feature=pages.find(p=>p.s.nav)||pages[0];
    const rest=pages.filter(p=>p!==feature).sort((a,b)=>b.s.count-a.s.count);
    return `<div class="menu-wiki">${feature?`<button class="menu-wiki-feature" data-wiki="${feature.s.id}" style="${FIELD(feature.s.category)}">${feature.f.logo?`<img src="${esc(feature.f.logo.local)}" alt="">`:''}<span><small>いちばんまとまった記事</small><strong>${esc(feature.s.name)}</strong><span>${esc(feature.f.lead)}</span></span></button>`:''}<ul class="menu-list">${rest.map(({s})=>`<li><button data-wiki="${s.id}" style="${FIELD(s.category)}"><strong><span class="menu-mark" aria-hidden="true"></span>${esc(s.name.replace(/\u3000/g,' '))}</strong><span>${esc(catById.get(s.category))}</span></button></li>`).join('')}</ul></div>`;
  }
  function openMenu(key){
    const menu=$('nav-menu');
    if(openMenuKey===key){closeMenu();return;}
    openMenuKey=key;
    menu.innerHTML=`<div class="nav-menu-inner">${menuHtml(key)}</div>`;
    menu.hidden=false;
    document.querySelectorAll('.nav[data-menu]').forEach(b=>b.setAttribute('aria-expanded',String(b.dataset.menu===key)));
  }
  function closeMenu(focus){
    if(!openMenuKey)return;
    const key=openMenuKey;openMenuKey='';
    $('nav-menu').hidden=true;$('nav-menu').innerHTML='';
    document.querySelectorAll('.nav[data-menu]').forEach(b=>b.setAttribute('aria-expanded','false'));
    if(focus)document.querySelector(`.nav[data-menu="${key}"]`)?.focus();
  }
  function themeSection(t,standalone){
    const list=themeBlocks(t);
    return `<section class="theme-section" id="t-${t.id}" style="${FIELD(t.category)}">${standalone?'':`<header class="theme-head reveal"><h2>${esc(t.title)}</h2><p>${esc(t.lead)}</p><p class="theme-origins">出典 ${originsOf(list).map(esc).join('、')}</p><button class="link" data-theme="${t.id}">このテーマだけを開く ›</button></header>`}${t.id==='careers'?pickupsHtml()+careerStatsHtml():''}${t.id==='country'?countryHtml():''}${list.map(blockHtml).join('')}</section>`;
  }
  function renderTopic(){
    const pageEl=$('topic-view');
    if(state.view==='theme'){
      const t=themeById.get(state.theme);const list=themeBlocks(t);
      pageEl.innerHTML=`<header class="topic-hero" style="${FIELD(t.category)}"><div class="topic-hero-text"><p class="eyebrow"><button class="text-button on-field" data-topic="${t.category}">${esc(catById.get(t.category))}</button></p><h1>${esc(t.title)}</h1><p>${esc(t.lead)}${num(list.length)}のまとまり。</p><p class="topic-origins">出典 ${originsOf(list).map(esc).join('、')}</p></div><span class="topic-shape" aria-hidden="true"></span></header>
        <div class="topic-layout"><nav class="topic-toc" aria-label="まとまりの目次"><p class="eyebrow">まとまり</p><ol>${list.map(b=>`<li><button ${b.type==='wiki'?`data-wiki="${b.sourceId}"`:`data-jump="b-${b.id}"`}>${esc(b.title)}<small>${esc(B.TYPE[b.type])}</small></button></li>`).join('')}</ol></nav><div class="topic-body">${themeSection(t,true)}</div></div>`;
    } else {
      const c=state.category;const ts=themes.filter(t=>t.category===c);
      const n=ts.reduce((a,t)=>a+t.blocks.length,0);
      pageEl.innerHTML=`<header class="topic-hero" style="${FIELD(c)}"><div class="topic-hero-text"><p class="eyebrow">分野</p><h1>${esc(catById.get(c))}</h1><p>${esc(descriptions[c])}。${num(ts.length)}のテーマ・${num(n)}のまとまりを、内容ごとに並べています。</p><div class="topic-actions"><button class="button-secondary on-field" data-category="${c}">この分野の項目を探す ›</button></div></div><span class="topic-shape" aria-hidden="true"></span></header>
        ${c==='economy'&&D.companies?`<div class="econ-top" style="${FIELD(c)}">${companiesHtml()}<div class="section-heading econ-materials"><h2>資料のまとまり</h2><p>${ts.map(t=>esc(t.title)).join('、')}。表・図・本文を、資料の形のまま。</p></div></div>`:''}
        <div class="topic-layout"><nav class="topic-toc" aria-label="テーマの目次"><p class="eyebrow">テーマ</p><ol>${ts.map(t=>`<li><button data-jump="t-${t.id}">${esc(t.title)}<small>${num(t.blocks.length)}のまとまり</small></button></li>`).join('')}</ol></nav><div class="topic-body">${ts.map(t=>themeSection(t,false)).join('')||'<p class="muted">この分野には、まだ読めた資料がありません。</p>'}</div></div>`;
    }
    reveal();
    if(state.anchor) requestAnimationFrame(()=>document.getElementById('b-'+state.anchor)?.scrollIntoView({block:'start'}));
  }
  // ロゴ一覧: every logo, one card per company or university (scripts/logos.py).
  function renderLogos(){
    const groups=(D.logos?.groups||[]).filter(g=>g.cards.length);
    const field={companies:'economy',universities:'education'};
    const open=o=>o.record?`data-open="r:${o.record}"`:o.wiki?`data-wiki="${o.wiki}" data-anchor="${o.anchor||''}"`:`data-theme="${o.theme}" data-anchor="${o.anchor||''}"`;
    const card=(g,c)=>{const origins=[...new Set(c.images.flatMap(i=>i.origins.map(o=>o.split(' · ')[0].replace(/\u3000/g,' '))))];const ai=g.id==='universities';
      return `<li class="logo-card" data-name="${esc(normal([c.name,...c.aliases].join(' ')))}"><button ${open(c.open)}><span class="logo-pics${c.images.length>1?' two':''}">${c.images.map(i=>`<img src="${esc(i.src)}" alt="${esc(c.name)}のロゴ${ai?'（指示のもとでAIで生成した画像）':''}" loading="lazy">`).join('')}</span><strong>${esc(c.name)}</strong>${c.aliases.length?`<span class="logo-alias">${c.aliases.map(esc).join('、')}</span>`:''}<small>${origins.map(esc).join(' / ')}</small></button></li>`;};
    const total=groups.reduce((a,g)=>a+g.cards.length,0);
    $('topic-view').innerHTML=`<header class="topic-hero" style="${FIELD('economy')}"><div class="topic-hero-text"><p class="eyebrow">ロゴ一覧</p><h1>企業と大学のロゴ</h1><p>${groups.map(g=>`${esc(g.title)} ${num(g.cards.length)}`).join('、')}。表計算のロゴの列、Wikiのページ、大学ロゴのフォルダから集め、同じ絵は一つにまとめています。押すとその項目を開きます。</p></div><span class="topic-shape" aria-hidden="true"></span></header>
      <div class="logos-tools"><label class="search-field logo-filter"><svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><circle cx="10.5" cy="10.5" r="6.5"/><path d="m15.5 15.5 5 5"/></svg><input id="logo-filter" type="search" aria-label="ロゴを名前で絞り込む" placeholder="名前で絞り込む"></label><span id="logo-count" class="muted" role="status" aria-live="polite">${num(total)}件</span><nav class="logos-jump" aria-label="ロゴの分類">${groups.map(g=>`<button class="chip" data-jump="logos-${g.id}">${esc(g.title)}</button>`).join('')}</nav></div>
      ${groups.map(g=>`<section class="logo-group" id="logos-${g.id}" style="${FIELD(field[g.id]||'other')}"><header class="logo-group-head"><h2>${esc(g.title)}<small>${num(g.cards.length)}</small></h2>${g.note?`<p class="logo-note">${esc(g.note)}</p>`:''}</header><ul class="logo-grid">${g.cards.map(c=>card(g,c)).join('')}</ul></section>`).join('')}`;
  }
  document.addEventListener('input',event=>{
    if(event.target.id!=='company-filter')return;
    const terms=normal(event.target.value).split(' ').filter(Boolean);
    document.querySelectorAll('.company-rows li').forEach(li=>{li.hidden=!terms.every(t=>li.dataset.name.includes(t));});
  });
  document.addEventListener('input',event=>{
    if(event.target.id!=='logo-filter')return;
    const terms=normal(event.target.value).split(' ').filter(Boolean);let shown=0;
    document.querySelectorAll('.logo-card').forEach(li=>{const on=terms.every(t=>li.dataset.name.includes(t));li.hidden=!on;shown+=on;});
    document.querySelectorAll('.logo-group').forEach(g=>{g.hidden=!g.querySelector('.logo-card:not([hidden])');});
    $('logo-count').textContent=`${num(shown)}件`;
  });
  function fillFilters() {
    const people=state.view==='people';
    for(const id of ['category-select','source-select','kind-select','section-select'])$(id).closest('label').hidden=people;
    $('quick-categories').hidden=people;
    $('query').placeholder=people?'名前、大学、組織、経歴から検索…':'キーワードで絞り込む…';
    $('query').value = state.query;
    $('category-select').value = state.category;
    $('source-select').value = state.source;
    $('sort-select').value = state.sort;
    $('sort-select').options[0].textContent=people?'現実味のある順':'資料順';
    $('sort-ties').hidden=!people;
    $('kind-select').value = state.kind;
    $('kind-select').closest('label').hidden=people||state.view==='sources';
    const careerSource=D.sources.find(s=>s.name==='LMU人物経歴.xlsx');
    const selectedSheet=(D.sheets||[]).find(s=>s.sourceId===(people?careerSource?.id:state.source)&&(!state.section||s.name===state.section));
    $('sheet-link').hidden=!selectedSheet;
    if(selectedSheet)$('sheet-link').href=X.href(selectedSheet.id);
    const source = sourceById.get(state.source);
    $('section-select').innerHTML = '<option value="">すべて</option>' + (source?.sections || []).map(s=>`<option value="${esc(s)}">${esc(s)}</option>`).join('');
    $('section-select').value = state.section;
    $('section-select').disabled = !source?.sections.length;
    $('section-label').hidden = people||state.view==='sources';
    $('source-select').closest('label').hidden = people||state.view==='sources';
    $('quick-categories').innerHTML = [{id:'',name:'すべて'},...D.categories].map(c=>`<button class="chip${state.category===c.id?' active':''}" data-chip="${c.id}" aria-pressed="${state.category===c.id}">${esc(c.name)}</button>`).join('');
  }
  function resultList() {
    let entries;
    if (state.view==='sources') entries = D.sources.map(s=>({type:'s',item:s}));
    else if (state.view==='people') entries=careers.map(r=>({type:'r',item:r}));
    else if (state.view==='saved') entries = [...bookmarks].flatMap(key=>{const [type,id]=key.split(':');const item=(type==='s'?sourceById:recordById).get(id);return item?[{type,item}]:[];});
    else entries = D.records.map(r=>({type:'r',item:r}));
    const terms = normal(state.query).split(' ').filter(Boolean);
    entries = entries.filter(({type,item})=>(state.view==='people'||((!state.category||item.category===state.category)&&(!state.source||(type==='s'?item.id:item.sourceId)===state.source)&&(!state.section||item.section===state.section)&&(!state.kind||(item.kind||'document')===state.kind)))&&terms.every(t=>searchable.get(type+':'+item.id)?.includes(t)));
    if (state.view==='people'&&state.sort==='ties') entries.sort((a,b)=>tieCount(b.item)-tieCount(a.item));
    else if (state.view==='people'&&state.sort!=='name') entries.sort((a,b)=>realism(b.item)-realism(a.item)||tieCount(b.item)-tieCount(a.item));
    if (state.sort==='name') entries.sort((a,b)=>(a.item.title||a.item.name).localeCompare(b.item.title||b.item.name,'ja'));
    return entries;
  }
  function renderResults() {
    filtered = resultList();
    const pages = Math.max(1,Math.ceil(filtered.length/PAGE_SIZE));
    state.page = Math.max(1,Math.min(pages,Number(state.page)||1));
    $('result-count').textContent = `${num(filtered.length)} 件${state.query?' /「'+state.query+'」':''}${state.source?' / '+sourceById.get(state.source).name:''}${state.view==='people'&&state.sort!=='name'&&state.sort!=='ties'?' · 現実にありそうな経歴から順に（Claudeが経歴を読んで付けた順）':''}`;
    $('cards-button').classList.toggle('selected',state.layout==='cards'); $('cards-button').setAttribute('aria-pressed',String(state.layout==='cards'));
    $('table-button').classList.toggle('selected',state.layout==='table'); $('table-button').setAttribute('aria-pressed',String(state.layout==='table'));
    const page = filtered.slice((state.page-1)*PAGE_SIZE,state.page*PAGE_SIZE);
    if (!page.length) {
      const saved = state.view==='saved';
      $('results').innerHTML = `<div class="empty"><h3>${saved?'ブックマークはまだありません':'該当する項目がありません'}</h3><p>${saved?'カードのブックマークを押すと、このブラウザに保存できます。条件を設定している場合は、解除すると保存済みの項目を表示できます。':'別のキーワードや分野でお試しください。本文未収録の資料は、資料ライブラリから資料名で探せます。'}</p><button class="button-secondary" id="empty-reset">条件をクリア</button><button class="button-secondary" data-view="sources">資料一覧を見る</button></div>`;
    } else if (state.layout==='cards') $('results').innerHTML = `<div class="result-grid">${page.map(({type,item})=>type==='s'?sourceCard(item):recordCard(item)).join('')}</div>`;
    else $('results').innerHTML = `<div class="table-scroll"><table><thead><tr><th>項目・資料名</th><th>分野</th><th>出典・収録状況</th><th>保存</th></tr></thead><tbody>${page.map(({type,item})=>`<tr><td><button class="text-button" data-open="${type}:${item.id}">${highlight(item.title||item.name)}</button></td><td>${esc(catById.get(item.category))}</td><td>${type==='s'?status(item):`${esc(sourceById.get(item.sourceId).name)}<br><span class="muted">${esc(item.location)}</span>`}</td><td>${bookmarkButton(type,item.id)}</td></tr>`).join('')}</tbody></table></div>`;
    $('pagination').innerHTML = pages>1?`<button data-page="${state.page-1}" ${state.page===1?'disabled':''}>‹ 前へ</button><span>${num(state.page)} / ${num(pages)}</span><button data-page="${state.page+1}" ${state.page===pages?'disabled':''}>次へ ›</button>`:'';
    $('export').disabled = !filtered.length;
  }
  function render() {
    const home = state.view==='home';
    const titles={logos:'ロゴ一覧',home:'ホーム',records:'検索',people:'人物経歴',sources:'資料',saved:'ブックマーク',page:sourceById.get(state.source)?.name||'',theme:themeById.get(state.theme)?.title||'',topic:catById.get(state.category)||''};
    document.title=home?'架空国家ラテンミトランの全て':`${titles[state.view]} | 架空国家ラテンミトランの全て`;
    const pageView=state.view==='page';
    const topicView=['topic','theme','logos'].includes(state.view);
    $('home-view').hidden = !home; $('explorer-view').hidden=home||pageView||topicView; $('page-view').hidden=!pageView; $('topic-view').hidden=!topicView;
    // Which top-bar entry the page belongs to: a view, the country overview, a field, or the wiki.
    const country=state.view==='theme'&&state.theme==='country';
    const section=country?'country':pageView?'wiki':state.view==='logos'?'logos':topicView?'fields':state.view;
    document.querySelectorAll('.globalnav-links .nav').forEach(el=>{const on=(el.dataset.view||el.dataset.nav||el.dataset.menu)===section;el.classList.toggle('active',on);if(on&&!el.dataset.menu)el.setAttribute('aria-current','page');else el.removeAttribute('aria-current');});
    // On a narrow screen the bar scrolls sideways: keep the current entry in sight.
    const current=document.querySelector('.globalnav-links .nav.active');
    if(current){const bar=current.parentElement;if(current.offsetLeft<bar.scrollLeft||current.offsetLeft+current.offsetWidth>bar.scrollLeft+bar.clientWidth)bar.scrollLeft=current.offsetLeft-16;}
    if (home) renderHome();
    else if (pageView) renderPage();
    else if (state.view==='logos') renderLogos();
    else if (topicView) renderTopic();
    else {
      $('explorer-title').textContent=titles[state.view];
      $('explorer-description').textContent={records:'資料の本文を、分野やキーワードから。各項目には出典を添えています。',people:`${num(careers.length)}人の学びと仕事、その歩み。名前・大学・組織などから探して、経歴を年表で読む。`,sources:'この世界を形づくる、原資料の目録。本文の収録状況も確認できます。',saved:'あとで読みたい設定や資料を、このブラウザに保存。'}[state.view];
      $('career-stats').innerHTML=state.view==='people'?pickupsHtml()+careerStatsHtml():'';$('career-stats').hidden=state.view!=='people';reveal();
      fillFilters();renderResults();
    }
    if (state.item) showDetail(state.type,state.item,false);
  }
  function showDetail(type,id,push=true) {
    const item=(type==='s'?sourceById:recordById).get(id); if(!item) return;
    if(push){state.item=id;state.type=type;writeURL();}
    let html;
    if(type==='s') {
      const s=item;
      html=`<div class="detail-meta"><span class="file-format">${esc(s.format)}</span><span class="tag">${esc(catById.get(s.category))}</span>${status(s)}</div><h2>${esc(s.name)}</h2>${s.format==='WEB'?`<p><a class="link" href="${esc(s.url)}" target="_blank" rel="noopener noreferrer">${esc(decodeURI(s.url))} ›</a></p><p class="muted">Wikiの最終更新：${esc(s.lastModified||'不明')} · 取り込み：${esc(dateTime(s.fetchedAt))}</p>`:`<p>${esc(s.path)} · ${size(s.size)}</p>`}<p>${s.status==='imported'?`${num(s.count)}項目を収録しています。${s.format==='WEB'?'見出しごとの本文と、表に載っている人物を一件ずつ読めます。':'資料全体またはシートを選んで読み進められます。'}`:s.status==='online'?'この資料はOneDriveのオンラインのみの状態です。Finderでダウンロードしたあと、索引を更新すると対応するOffice資料の本文を収録できます。':s.status==='error'?'この資料は読み込みに失敗しました。ファイルを確認し、索引を更新してください。':'資料名と分類を登録しています。この形式の本文・画像の表示にはまだ対応していません。'}</p>${s.error?`<p>${esc(s.error)}</p>`:''}<div class="detail-actions">${s.format==='WEB'&&s.status==='imported'?`<button class="button-primary" data-wiki="${s.id}">ページ全体を読む ›</button>`:blocksOf(s.id).length?`<button class="button-primary" data-source="${s.id}">この資料のテーマを開く ›</button>`:''}${s.count?`<button class="button-secondary" data-read="${s.id}">${s.format==='WEB'?'項目ごとに探す ›':'この資料の本文を読む ›'}</button>`:''}${bookmarkButton('s',s.id)}<button class="text-button" data-copy>この画面のURLをコピー</button></div>${s.sections.length?`<h3>${s.format==='WEB'?'見出しから読む':'シート・区分から読む'}</h3><div class="section-list">${s.sections.map(section=>`<button class="chip" data-read="${s.id}" data-section="${esc(section)}">${esc(section)}</button>`).join('')}</div>`:''}${s.format==='WEB'?`<h3>目次</h3><ol class="web-toc">${D.records.filter(r=>r.sourceId===s.id&&r.kind!=='person').map(r=>`<li><button class="text-button" data-open="r:${r.id}">${esc(r.location==='冒頭'?r.title:r.location)}</button></li>`).join('')}</ol>`:''}${s.format==='XLSX'?`<h3>元シートの配置</h3><div class="section-list">${(D.sheets||[]).filter(sheet=>sheet.sourceId===s.id).map(sheet=>`<a class="chip sheet-open-link" href="${X.href(sheet.id)}">${esc(sheet.name)} ›</a>`).join('')}</div>`:''}${s.format==='WEB'?'<p class="detail-source">Webページは取り込み時に保存したスナップショットを表示しています。最新の内容は scripts/web_sources.py --fetch で再取得してください。</p>':''}`;
    } else {
      const r=item;const s=sourceById.get(r.sourceId);
      html=`<div class="detail-meta"><span class="tag">${esc(catById.get(r.category))}</span><span class="muted">${esc(r.location)}</span></div><h2>${esc(r.title)}</h2><div class="detail-actions">${bookmarkButton('r',r.id)}<button class="text-button" data-copy>この画面のURLをコピー</button><button class="text-button" data-read="${s.id}" data-section="${esc(r.section)}">同じ資料を読む ›</button>${r.blockId&&blockById.get(r.blockId)?`<button class="text-button" data-theme="${blockById.get(r.blockId).theme}" data-anchor="${r.blockId}">「${esc(themeById.get(blockById.get(r.blockId).theme)?.title||'')}」で見る ›</button>`:''}</div>`+(cityMapLink(r)?`<p>${cityMapLink(r,'button-primary')}</p>`:'')+cardLinks(r)+tiesHtml(r);
      if(s.format==='WEB'){const home=r.kind==='person'?D.records.filter(c=>c.sourceId===s.id&&c.kind!=='person'&&(r.location===c.location||r.location.startsWith(c.location+' › '))).sort((a,b)=>b.location.length-a.location.length)[0]:r;html+=`<p><button class="button-primary" data-wiki="${s.id}" data-anchor="${home&&home.location!=='冒頭'?home.id:''}">${esc(s.name)} の全体ページで読む ›</button></p>`+webRecord(r,s);}
      else if(r.sheetId) html+=X.render(r);
      else if(r.cells) html+=`<div class="table-scroll"><table class="detail-table"><thead><tr><th>セル・項目</th><th>設定本文</th></tr></thead><tbody>${r.cells.map(c=>`<tr><td>${esc(c.cell)}${c.label?'<br>'+esc(c.label):''}</td><td>${esc(c.value)}${c.formula?`<span class="formula">数式: =${esc(c.formula)}</span>`:''}${c.value.trim() && c.value.length<=100 && !/^[\d.,+%\s-]+$/.test(c.value)?`<br><button class="text-button" data-cross="${esc(c.value)}">この語を横断検索 ›</button>`:''}</td></tr>`).join('')}</tbody></table></div>`;
      else html+=`<div class="detail-content">${esc(r.text)}</div>`;
      html+=`<div class="detail-source">出典：${s.format==='WEB'?esc(s.name)+'（'+esc(decodeURI(s.url))+'）':esc(s.path)}<br>収録位置：${esc(r.location)}<br>${s.format==='WEB'?`原ページの記述を収録しています。Wikiの最終更新 ${esc(s.lastModified||'不明')}、取り込み ${esc(dateTime(s.fetchedAt))} 時点の内容です。`:'原資料の記述を収録しています。数式の値はExcelファイルに保存された時点の値です。'}</div><div class="detail-actions"><button class="text-button" data-open="s:${s.id}">原資料の情報を見る ›</button></div>`;
      const chapters=s.format==='WEB'?D.records.filter(other=>other.sourceId===r.sourceId&&other.kind!=='person'):[];
      const at=chapters.findIndex(other=>other.id===r.id);
      if(at>=0){const prev=chapters[at-1],next=chapters[at+1];html+=`<div class="chapter-nav">${prev?`<button class="button-secondary" data-open="r:${prev.id}">‹ ${esc(prev.title)}</button>`:'<span></span>'}${next?`<button class="button-secondary" data-open="r:${next.id}">${esc(next.title)} ›</button>`:''}</div>`;}
      if(s.format==='WEB'&&r.kind==='person'){
        const parent=chapters.filter(c=>r.location===c.location||r.location.startsWith(c.location+' › ')).sort((a,b)=>b.location.length-a.location.length)[0];
        const peers=D.records.filter(other=>other.sourceId===r.sourceId&&other.kind==='person'&&other.location===r.location&&other.id!==r.id);
        html+=`<h3>同じ表の人物</h3><div class="section-list">${parent?`<button class="chip" data-open="r:${parent.id}">表全体：${esc(parent.title)} ›</button>`:''}${peers.map(other=>`<button class="chip" data-open="r:${other.id}">${esc(other.title)}</button>`).join('')}</div>`;
      }
      const siblings=s.format==='WEB'?(at>=0?D.records.filter(other=>other.sourceId===r.sourceId&&other.kind==='person'&&(other.location===r.location||other.location.startsWith(r.location+' › '))):[]):D.records.filter(other=>other.sourceId===r.sourceId && other.section===r.section && other.id!==r.id).slice(0,3);
      if(s.format==='WEB'&&siblings.length) html+=`<h3>この節に登場する人物</h3><div class="section-list">${siblings.map(other=>`<button class="chip" data-open="r:${other.id}">${esc(other.title)}</button>`).join('')}</div>`;
      else if(siblings.length) html+=`<h3>${s.format==='WEB'?'同じ見出しの項目':'同じシート・区分の項目'}</h3><div class="related">${siblings.map(other=>`<button data-open="r:${other.id}">${esc(other.title)} ›</button>`).join('')}</div>`;
    }
    $('detail-content').innerHTML=html;
    if(!$('detail').open) $('detail').showModal();
    $('detail').scrollTop=0;
  }
  function restore() {
    const p=new URLSearchParams(location.hash.slice(1));
    state={anchor:p.get('anchor')||'',kind:p.get('kind')||'',view:p.get('view')||'home',theme:p.get('theme')||'',query:p.get('query')||'',category:p.get('category')||'',source:p.get('source')||'',section:p.get('section')||'',sort:p.get('sort')||'source',page:Number(p.get('page'))||1,layout:p.get('layout')||'cards',item:p.get('item')||'',type:p.get('type')||''};
    // Old links to a file's page open the theme of its first block.
    if(state.view==='source'&&sourceById.has(state.source)){const b=blockById.get(state.anchor)||blocksOf(state.source)[0];state.view=b?'theme':'home';state.theme=b?.theme||'';state.anchor=b?.id||'';state.source='';}
    if(!['home','records','people','sources','saved','page','topic','theme','logos'].includes(state.view))state.view='home';
    if(state.view==='theme'&&!themeById.has(state.theme))state.view='home';
    toPage();
    if(state.view==='page'&&sourceById.get(state.source)?.format!=='WEB')state.view='home';
    if(!catById.has(state.category))state.category='';
    if(state.view==='topic'&&!state.category)state.view='home';
    if(!sourceById.has(state.source))state.source='';
    if(!sourceById.get(state.source)?.sections.includes(state.section))state.section='';
    if(!['cards','table'].includes(state.layout))state.layout='cards';
    if($('detail').open)$('detail').close();
    render();
  }
  $('category-select').innerHTML='<option value="">すべての分野</option>'+D.categories.map(c=>`<option value="${c.id}">${c.name}</option>`).join('');
  $('source-select').innerHTML='<option value="">すべての資料</option>'+D.sources.map(s=>`<option value="${s.id}">${esc(s.name)}</option>`).join('');
  $('kind-select').innerHTML='<option value="">すべての種類</option>'+Object.entries(X.labels).filter(([key])=>D.records.some(r=>(r.kind||'document')===key)).map(([key,label])=>`<option value="${key}">${esc(label)}</option>`).join('');
  $('updated').textContent='索引更新 '+new Date(D.builtAt).toLocaleDateString('ja-JP');
  document.addEventListener('click',async event=>{
    const row=event.target.closest('tr[data-open]');
    if(row&&!event.target.closest('button,a')){const [type,id]=row.dataset.open.split(':');showDetail(type,id);return;}
    // National map: a state (shape or list button) opens its panel; a dot opens its place.
    const area=event.target.closest('[data-area]');
    if(area){selectArea(blockById.get(area.dataset.block),area.dataset.area);return;}
    const dot=event.target.closest('g[data-open]');
    if(dot){const [type,id]=dot.dataset.open.split(':');showDetail(type,id);return;}
    if(openMenuKey&&!event.target.closest('.globalnav'))closeMenu();
    const el=event.target.closest('button,a.brand');if(!el)return;
    if(el.dataset.menu){openMenu(el.dataset.menu);return;}
    if(el.matches('a.brand')){event.preventDefault();navigate({view:'home',query:'',category:'',source:'',section:'',kind:''});return;}
    if(el.dataset.view){navigate({view:el.dataset.view,query:'',category:'',source:'',section:'',kind:''});window.scrollTo(0,0);}
    else if(el.hasAttribute('data-category')){navigate({view:'records',category:el.dataset.category,query:'',source:'',section:'',kind:''});window.scrollTo(0,0);}
    else if(el.dataset.topic){navigate({view:'topic',category:el.dataset.topic,query:'',source:'',section:'',kind:''});window.scrollTo(0,0);}
    else if(el.dataset.theme){navigate({view:'theme',theme:el.dataset.theme,anchor:el.dataset.anchor||'',query:'',category:'',source:'',section:'',kind:''});if(!el.dataset.anchor)window.scrollTo(0,0);}
    else if(el.dataset.source){const b=blockById.get(el.dataset.anchor)||blocksOf(el.dataset.source)[0];if(b){navigate({view:'theme',theme:b.theme,anchor:b.id,query:'',category:'',source:'',section:'',kind:''});}else showDetail('s',el.dataset.source);}
    else if(el.dataset.expand){expanded.add(el.dataset.expand);const b=blockById.get(el.dataset.expand);document.getElementById('b-'+b.id).outerHTML=blockHtml(b);}
    else if(el.dataset.md){const b=blockById.get(el.dataset.md);try{await navigator.clipboard.writeText(B.markdown(b,`${b.title}（出典 ${originOf(b)}）`));toast('Markdownでコピーしました');}catch{toast('この環境ではコピーできません');}}
    else if(el.hasAttribute('data-chip'))navigate({category:el.dataset.chip,source:'',section:''});
    else if(el.dataset.wiki){navigate({view:'page',source:el.dataset.wiki,anchor:el.dataset.anchor||'',query:'',category:'',section:'',kind:''});if(!el.dataset.anchor)window.scrollTo(0,0);}
    else if(el.dataset.people){navigate({view:'people',query:el.dataset.people,category:'',source:'',section:'',kind:''});window.scrollTo(0,0);}
    else if(el.dataset.search){navigate({view:'records',query:el.dataset.search,category:'',source:'',section:'',kind:''});window.scrollTo(0,0);}
    else if(el.dataset.jump){document.getElementById(el.dataset.jump)?.scrollIntoView({behavior:'smooth',block:'start'});}
    else if(el.dataset.open){const [type,id]=el.dataset.open.split(':');const r=type==='r'?recordById.get(id):null;const sid=type==='s'?id:r?.sourceId;
      if(sourceById.get(sid)?.format==='WEB'&&r?.kind!=='person'&&!(state.view==='page'&&state.source===sid)){navigate({view:'page',source:sid,anchor:r&&r.location!=='冒頭'?r.id:'',query:'',category:'',section:'',kind:''});if(!r||r.location==='冒頭')window.scrollTo(0,0);}
      else showDetail(type,id);}
    else if(el.dataset.save){const key=el.dataset.save;bookmarks.has(key)?bookmarks.delete(key):bookmarks.add(key);try{localStorage.setItem('world-archive-bookmarks-v2',JSON.stringify([...bookmarks]));toast(bookmarks.has(key)?'ブックマークに保存しました':'ブックマークから削除しました');}catch{toast('この環境では保存できません。ブラウザの設定を確認してください。');}if(state.view!=='home')renderResults();if($('detail').open)showDetail(state.type,state.item,false);}
    else if(el.dataset.read){navigate({view:'records',source:el.dataset.read,section:el.dataset.section||'',category:'',query:'',kind:''});window.scrollTo(0,0);}
    else if(el.dataset.cross){navigate({view:'records',query:el.dataset.cross,category:'',source:'',section:'',kind:''});window.scrollTo(0,0);}
    else if(el.dataset.page){state.page=Number(el.dataset.page);writeURL();renderResults();document.querySelector('#explorer-view .results-header').scrollIntoView({block:'start'});}  // To the list's own head (count and layout), not above the stats and picks.
    else if(el.hasAttribute('data-copy')){try{await navigator.clipboard.writeText(location.href);toast('URLをコピーしました');}catch{toast('アドレスバーのURLをコピーしてください');}}
    else if(el.hasAttribute('data-about')||['help','about-open'].includes(el.id))$('about').showModal();
    else if(el.id==='about-close')$('about').close();
    else if(el.id==='detail-close'){$('detail').close();state.item='';state.type='';writeURL(true);}
    else if(['reset','empty-reset'].includes(el.id))navigate({query:'',category:'',source:'',section:'',kind:''});
  });
  $('detail').addEventListener('cancel',()=>{state.item='';state.type='';writeURL(true);});
  let searchTimer;
  $('query').addEventListener('input',()=>{clearTimeout(searchTimer);searchTimer=setTimeout(()=>{state.query=$('query').value;state.page=1;writeURL(true);renderResults();},130);});
  $('hero-search').addEventListener('submit',event=>{event.preventDefault();navigate({view:'records',query:$('hero-query').value.trim(),category:'',source:'',section:''});});
  $('category-select').addEventListener('change',()=>navigate({category:$('category-select').value,source:'',section:''}));
  $('source-select').addEventListener('change',()=>navigate({source:$('source-select').value,section:'',category:''}));
  $('section-select').addEventListener('change',()=>navigate({section:$('section-select').value}));
  $('kind-select').addEventListener('change',()=>navigate({kind:$('kind-select').value}));
  $('sort-select').addEventListener('change',()=>navigate({sort:$('sort-select').value}));
  $('cards-button').addEventListener('click',()=>{state.layout='cards';writeURL(true);renderResults();});
  $('table-button').addEventListener('click',()=>{state.layout='table';writeURL(true);renderResults();});
  $('export').addEventListener('click',()=>{const data=filtered.map(({type,item})=>({...item,entryType:type==='s'?'source':'record',source:type==='r'?sourceById.get(item.sourceId).path:item.path}));const blob=new Blob([JSON.stringify(data,null,2)],{type:'application/json;charset=utf-8'});const href=URL.createObjectURL(blob);const a=document.createElement('a');a.href=href;a.download='world-archive-results.json';a.click();setTimeout(()=>URL.revokeObjectURL(href),1000);});
  document.addEventListener('keydown',event=>{const row=event.target.closest?.('tr[data-open]');if(row&&event.key==='Enter'){const [type,id]=row.dataset.open.split(':');showDetail(type,id);}});
  document.addEventListener('keydown',event=>{if(event.key==='Escape'&&openMenuKey){closeMenu(true);}});
  document.addEventListener('keydown',event=>{if(event.key==='/'&&!['INPUT','TEXTAREA','SELECT'].includes(document.activeElement.tagName)&&!$('detail').open&&!$('about').open){event.preventDefault();if(state.view==='home')$('hero-query').focus();else $('query').focus();}});
  window.addEventListener('popstate',restore);
  restore();
})();
