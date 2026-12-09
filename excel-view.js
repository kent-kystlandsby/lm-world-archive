'use strict';
window.ExcelView=(()=>{
  const labels={person:'人物・経歴',company:'企業',university:'大学',place:'地図上の施設・地名',area:'州・区域',building:'建物・フロア',tenant:'ビルの入居者',course:'科目',organization:'組織',investment:'投資機関',statistics:'統計表',collection:'グループ・施設一覧',diagram:'SmartArt組織図',layout:'配置資料（未構造化）',history:'社史・沿革',document:'文書・スライド'};
  const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  function href(id,cell=''){return './sheet.html#'+new URLSearchParams({sheet:id,...(cell?{cell}:{})});}
  function tree(nodes){const byParent=new Map();for(const n of nodes){const key=n.parent||'';if(!byParent.has(key))byParent.set(key,[]);byParent.get(key).push(n);}const visit=(id,seen=new Set())=>`<ul class="org-tree">${(byParent.get(id)||[]).filter(n=>!seen.has(n.id)).map(n=>`<li><span>${esc(n.name)}</span><button class="text-button" data-cross="${esc(n.name)}">横断検索 ›</button>${(byParent.get(n.id)||[]).length?`<details open><summary>下位の組織</summary>${visit(n.id,new Set([...seen,n.id]))}</details>`:''}</li>`).join('')}</ul>`;return visit('');}
  function value(c){if(c.image)return `<img class="cell-image" src="${esc(c.image.src)}" alt="${esc(c.image.alt||c.label||'')}" loading="lazy">`;return c.type==='e'?`<span class="muted">${c.label==='ロゴ'?'画像セル：プレビュー未対応':`元セルのエラー値：${esc(c.value)}`}</span>`:esc(c.display??c.value);}
  function render(r){
    let html=`${r.context?.length?`<div class="record-context">${r.context.map(c=>`<span>${esc(c)}</span>`).join('<span aria-hidden="true">›</span>')}</div>`:''}${r.readingNote?`<p class="reading-note">${esc(r.readingNote)}</p>`:''}<p><a class="link" href="${href(r.sheetId,r.cells?.find(c=>c.col>0)?.cell)}">元シートのこの位置を確認 ›</a>${r.onMap?`<a class="link map-link" href="./map.html#place=${encodeURIComponent(r.cells[0].cell)}">市内地図で見る ›</a>`:''}</p>`;
    if(r.kind==='diagram')return html+tree(r.diagram.nodes);
    if(r.kind==='layout')return html+'<p class="muted">この範囲は原表として保存しています。人物や組織などの設定項目には自動変換していません。</p>';
    const cells=r.cells||[];const rows=new Map();for(const c of cells){if(!rows.has(c.row))rows.set(c.row,[]);rows.get(c.row).push(c);}
    if(r.profileType==='career') {
      html+='<ol class="career-timeline">'+[...rows.values()].filter(cs=>cs.some(c=>c.col!==1)).map(cs=>{
        const year=cs.find(c=>c.col===4),entry=cs.find(c=>c.col===3),note=cs.find(c=>c.col===2);
        return `<li><div class="career-year">${year?value(year):'<span class="muted">—</span>'}</div><div class="career-step">${entry?`<p>${value(entry)}</p>`:''}${note?`<p class="career-note">${value(note)}</p>`:''}</div></li>`;
      }).join('')+'</ol>';
    }
    else if((r.kind==='company'||r.kind==='organization')&&rows.size>1&&cells.every(c=>c.col<=2)&&cells.some(c=>c.col===2&&c.label)){
      // A names the item, B is its value; an A cell alone (区分) heads the rows under it.
      html+='<dl class="entity-fields">'+cells.filter(c=>c.col===2||c.label==='区分').map(c=>`<div><dt>${esc(c.label||'補記')}</dt><dd>${value(c)}</dd></div>`).join('')+'</dl>';
    }
    else if(r.kind==='company'&&cells.every(c=>c.label)){
      // Profile fields in source order; a property's use and a group company's CEO follow their own line.
      const items=[];for(const c of cells){const last=items[items.length-1];if(last&&((c.label==='用途'&&last.label==='管理不動産')||(c.label.endsWith('CEO')&&last.label.startsWith('グループ会社'))))last.extra.push(c);else items.push({label:c.label,cell:c,extra:[]});}
      html+='<dl class="entity-fields">'+items.map(i=>`<div><dt>${esc(i.label)}</dt><dd>${value(i.cell)}${i.extra.map(c=>` <span class="muted">${c.label.endsWith('CEO')?'CEO ':''}${value(c)}</span>`).join('')}</dd></div>`).join('')+'</dl>';
    }
    else if(rows.size===1){html+='<dl class="entity-fields">'+cells.map(c=>`<div><dt>${esc(c.label||'原表の記述')}</dt><dd>${value(c)}</dd></div>`).join('')+'</dl>';}
    else {
      const columns=[...new Set(cells.map(c=>c.col))].sort((a,b)=>a-b);
      // Rows written as headings inside the range (架人: 学位|学歴|学歴年) are shown as headings where they stand.
      const inner=cells.some(c=>c.label==='見出し');
      const heading=col=>inner?'':cells.find(c=>c.col===col&&c.label)?.label||'';
      html+=`<div class="table-scroll"><table class="entity-table">${columns.some(col=>heading(col))?`<thead><tr>${columns.map(col=>`<th>${esc(heading(col))}</th>`).join('')}</tr></thead>`:''}<tbody>${[...rows].map(([row,cs])=>{const head=cs.every(c=>c.label==='見出し');return `<tr>${columns.map(col=>{const c=cs.find(c=>c.col===col);return head?`<th scope="col">${c?value(c):''}</th>`:`<td>${c?value(c):''}</td>`;}).join('')}</tr>`;}).join('')}</tbody></table></div>`;
    }
    html+=`<details class="raw-cells"><summary>出典のセル番地・保存値を確認</summary><div class="table-scroll"><table class="detail-table"><thead><tr><th>セル</th><th>元の保存値</th></tr></thead><tbody>${cells.slice(0,200).map(c=>`<tr><td>${esc(c.cell)}</td><td>${esc(c.value)}${c.formula?`<span class="formula">数式: =${esc(c.formula)}</span>`:''}${c.value.trim()&&c.value.length<=100&&!/^[\d.,+%\s-]+$/.test(c.value)?`<br><button class="text-button" data-cross="${esc(c.value)}">この語を横断検索 ›</button>`:''}</td></tr>`).join('')}</tbody></table></div>${cells.length>200?'<p class="muted">セル一覧は先頭200件です。全体は元シートの配置ビューで確認できます。</p>':''}</details>`;
    return html;
  }
  return {labels,href,render,tree};
})();
