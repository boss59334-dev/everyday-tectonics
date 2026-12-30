(() => {
  'use strict';
  const $ = id => document.getElementById(id);
  const root = $('page-atlas');
  const data = window.ET_ATLAS;
  if (!data || !Array.isArray(data.items) || !data.terms) {
    $('atIntro').textContent = '圖鑑資料暫時無法載入，請重新整理。';
    return;
  }
  const html = s => String(s ?? '').replace(/[&<>"']/g, c =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c]);
  const split = s => String(s || '').split(';').map(t => t.trim()).filter(Boolean);
  const norm = s => String(s || '').normalize('NFKC').toLowerCase().replace(/臺/g,'台').replace(/\s+/g,'');
  const code = r => r.objectid.replace(/^atlas-/,'');
  const facets = data.terms.facets, keys = Object.keys(facets);
  const aliases = new Map(Object.entries(data.terms.aliases).flatMap(([to, words]) =>
    words.map(word => [norm(word),to])));
  const records = new Map(data.items.map(r => [r.objectid,r]));
  const cases = data.items.filter(r => r.status === 'case');
  const details = data.items.filter(r => r.status === 'detail' && records.get(r.parent)?.status === 'case');
  const children = new Map(cases.map(r => [r.objectid,details.filter(d => d.parent === r.objectid)]));
  const groups = cases.map(r => {
    const family = [r,...children.get(r.objectid)];
    const tags = Object.fromEntries(keys.map(k => [k,new Set(family.flatMap(d=>split(d[k])))]));
    // Only observations enter the index. Questions about concealed parts stay out.
    const words = family.flatMap(d => [d.objectid,d.title,d.focus,d.description,d.detail_a,d.detail_b,
      ...keys.map(k=>d[k])]).map(norm);
    return {r,tags,words};
  });
  const choices = Object.fromEntries(keys.map(k => {
    const freq = new Map();
    for (const g of groups) for (const item of g.tags[k]) freq.set(item,(freq.get(item)||0)+1);
    return [k,[...freq.keys()].sort((a,b)=>freq.get(b)-freq.get(a))];
  }));
  function query(raw) {
    const q = raw.normalize('NFKC').toLowerCase().replace(/s\s*(型\s*)?([勾鉤])/gi,'s$1$2')
      .replace(/s型勾/g,'s型鉤').trim();
    return [...new Set(q.split(/[\s,，、;；+]+/u).filter(Boolean).map(t=>aliases.get(norm(t))||norm(t)))];
  }
  let chosen, raw, words, found, current, lastList, mobileFacet = 'parts';
  const openFacets = new Set();
  function readState() {
    const p = new URLSearchParams(location.hash.split('?').slice(1).join('?'));
    raw = (p.get('q') || '').slice(0,100);
    chosen = Object.fromEntries(keys.map(k=>[k,new Set(p.getAll(k).filter(v=>choices[k].includes(v)))]));
    $('atQuery').value = raw;
    match();
  }
  function url(id='') {
    const p = new URLSearchParams();
    if (raw.trim()) p.set('q', raw.trim());
    for (const k of keys) for (const value of chosen[k]) p.append(k,value);
    return '#atlas' + (id ? '/'+encodeURIComponent(id) : '') + (p.size ? '?'+p.toString() : '');
  }
  function matches(g,skip) {
    return keys.every(k=> k === skip || !chosen[k].size || [...chosen[k]].some(v=>g.tags[k].has(v)));
  }
  function match() {
    words = query(raw);
    found = groups.filter(g=>words.every(t=>g.words.some(x=>x.includes(norm(t)))));
  }
  const hits = () => found.filter(g=>matches(g)).map(g=>g.r);
  const label = r => '<span class="at-num">'+html(code(r))+'</span>　'+html(r.title);
  function link(r,text) {
    return '<a href="'+html(url(r.objectid))+'">'+(text||label(r))+'</a>';
  }
  function showFilters() {
    const tabs='<div class="at-switch" role="group" aria-label="切換篩選分類">'+keys.map(k=>
      '<button data-switch="'+k+'" aria-pressed="'+(mobileFacet===k)+'" aria-controls="options-'+k+'">'+
      html(facets[k])+(chosen[k].size?' ('+chosen[k].size+')':'')+'</button>').join('')+'</div>';
    $('atFacets').innerHTML = tabs + keys.map(k => {
      const scope = found.filter(g=>matches(g,k));
      const options = choices[k].map(v=>({v,n:scope.filter(g=>g.tags[k].has(v)).length,on:chosen[k].has(v)}));
      const limit = k==='category' ? 8 : 6;
      const expanded=openFacets.has(k);
      const canFold = options.length > limit;
      const shown = !canFold || expanded ? options : options.filter(t=>t.on || t.n).slice(0,limit);
      const extra = canFold && !expanded && shown.length < options.length;
      return '<div role="group" aria-label="'+html(facets[k])+'" class="at-row" id="options-'+k+'" data-active="'+(mobileFacet===k)+'"><b>'+html(facets[k])+'</b><div>'+
        (shown.length || extra ? '' : '<small>目前無符合項目</small>')+
        shown.map(({v,n,on})=>'<button data-key="'+k+'" data-val="'+html(v)+'" aria-pressed="'+on+'"'+
          (!n && !on?' disabled':'')+'>'+html(v)+' <small>'+n+'</small></button>').join('')+
        (canFold && (extra || expanded) ? '<button data-expand="'+k+'" class="at-more" aria-expanded="'+expanded+'">'+
          (expanded?'收合':'全部 '+options.length+' 項')+'</button>' : '')+
      '</div></div>';
    }).join('');
    const chips = (raw.trim() ? '<button data-delq>搜尋「'+html(raw.trim())+'」 ×</button>' : '')+
      keys.map(k=>[...chosen[k]].map(v=>'<button data-key="'+k+'" data-val="'+html(v)+'" data-remove>'+
        html(facets[k])+' · '+html(v)+' ×</button>').join('')).join('');
    $('atSelected').innerHTML = chips;
    $('atReset').disabled = !chips;
  }
  function tag(k,v) {
    const label = html(v);
    return '<a class="at-tag" href="#atlas?'+k+'='+encodeURIComponent(v)+'" aria-label="查看所有'+label+'案例">'+label+'</a>';
  }
  function drawing(r,loading='lazy') {
    return '<img src="objects/'+encodeURIComponent(r.filename)+'" alt="'+html(r.title+'構築示意，'+r.focus)+'" loading="'+loading+'" width="1280" height="912">';
  }
  function card(r) {
    const extra = children.get(r.objectid);
    return '<article class="at-card" id="card-'+html(r.objectid)+'"><a class="at-open" href="'+html(url(r.objectid))+'">'+
      '<div class="at-id"><span class="at-num">'+html(code(r))+'</span><span>'+html(r.location)+'</span></div>'+
      drawing(r)+'<h2>'+html(r.title)+'</h2><p>'+html(r.focus)+'</p></a>'+
      '<div class="at-tags">'+[...split(r.parts).slice(0,2).map(v=>tag('parts',v)),...split(r.methods).slice(0,1).map(v=>tag('methods',v))].join('')+'</div>'+
      (extra.length?'<div class="at-children">'+extra.map(d=>link(d,'細部 '+label(d))).join('')+'</div>':'')+'</article>';
  }
  function showList() {
    const results = hits();
    showFilters();
    $('atCount').textContent = results.length+' / '+cases.length+' 攤';
    const via = words.filter(t=>norm(t) && !norm(raw).includes(norm(t)));
    $('atNote').textContent = via.length ? '依「'+via.join('、')+'」查找'+(via.includes('掛鉤')?'，鉤型待核':'') :
      '同欄可複選，跨欄須同時符合';
    $('atCards').innerHTML = results.length ? results.map(card).join('') :
      '<div class="at-empty"><h2>找不到符合的攤位</h2><p>移除一個條件，或試試「籃筐」、「吊掛」。</p><button class="at-action" data-reset>重新看全部攤位</button></div>';
  }
  function refresh() {
    match();
    history.replaceState(history.state,'',url());
    showList();
  }
  function showRecord(r) {
    const back = '<a href="'+html(url())+'">回到圖鑑</a>';
    const wrap = $('atSingle');
    const title = r ? code(r)+' '+r.title : '查無圖版';
    document.title = title+' ｜ 構築圖鑑';
    if (!r || !['case','detail'].includes(r.status)) {
      wrap.innerHTML = '<div class="at-nav">'+back+'</div><h1>'+html(title)+'</h1><p>'+
        (r?'這張圖版暫停展示。'+html(r.description)+'待補查'+html(r.unconfirmed):'請回到圖鑑重新選擇。')+'</p>';
      return;
    }
    const parent = r.parent ? records.get(r.parent) : r;
    const results = hits(), pos = results.indexOf(parent);
    const neighbor = (idx,dir) => results[idx] ? link(results[idx],dir+' '+html(code(results[idx]))) : '';
    const same = [parent,...(children.get(parent.objectid)||[])].filter(d=>d!==r);
    const related = split(parent.related).map(id=>records.get(id)).filter(d=>d?.status==='case');
    function links(list, caption) {
      return list.length ? '<div class="at-links"><strong>'+caption+'</strong>'+list.map(d=>link(d)).join('')+'</div>' : '';
    }
    wrap.innerHTML = '<nav class="at-nav" aria-label="圖鑑翻頁">'+back+
      (pos>=0?'<div>'+neighbor(pos-1,'上一攤')+neighbor(pos+1,'下一攤')+'</div>':'')+'</nav>'+
      '<div class="at-title"><div><span class="kicker">ATLAS　/　'+html(code(r))+'　/　'+(r.parent?'同案細部':'主案')+
      '</span><h1>'+html(r.title)+'</h1></div><p>'+tag('location',r.location)+tag('category',r.category)+'</p></div>'+
      '<div class="at-spread"><div><figure><button id="atZoom" aria-label="放大構築示意圖">'+drawing(r,'eager')+
      '<span>放大 ＋</span></button><figcaption>軸測示意 · 無比例 · 重複件簡化<a download href="objects/'+encodeURIComponent(r.filename)+
      '">下載向量圖</a></figcaption></figure>'+links(same,r.parent?'回看主案':'看細部')+'</div>'+
      '<div class="at-text"><h2>'+html(r.focus)+'</h2><p>'+html(r.description)+'</p>'+
      '<dl><dt>Ａ</dt><dd>'+html(r.detail_a)+'</dd><dt>Ｂ</dt><dd>'+html(r.detail_b)+'</dd><dt>待核</dt><dd>'+html(r.unconfirmed)+'</dd></dl>'+
      ['parts','methods'].map(k=>'<div class="at-tags"><b>'+html(facets[k])+'</b>'+split(r[k]).map(v=>tag(k,v)).join('')+'</div>').join('')+
      '</div></div>'+links(related,'延伸比對')+
      '<div class="at-end"><span>'+html(r.rights)+'</span><span>舊圖版登錄日　'+html(r.date)+'</span></div>'+
      '<dialog id="atViewer" aria-label="放大構築示意圖"><form method="dialog"><button class="at-action">關閉 ×</button></form>'+
      '<div tabindex="0" class="at-pan">'+drawing(r)+'</div></dialog>';
    $('atZoom').addEventListener('click',()=>{
      const modal=$('atViewer');
      modal.showModal();
      const pan=modal.querySelector('.at-pan');
      pan.scrollLeft=(pan.scrollWidth-pan.clientWidth)/2;
    });
  }
  $('atForm').addEventListener('submit',ev=>{
    ev.preventDefault();
    raw=$('atQuery').value;
    refresh();
    $('atResults').focus({preventScroll:true});
    $('atResults').scrollIntoView({block:'start'});
  });
  $('atQuery').addEventListener('input',ev=>{
    if (!ev.isComposing) {raw=ev.target.value; refresh();}
  });
  $('atQuery').addEventListener('compositionend',ev=>{raw=ev.target.value;refresh();});
  root.addEventListener('click',ev=>{
    const a=ev.target.closest('a');
    if (a && a.closest('#atCards') && a.hash.startsWith('#atlas/')) {
      lastList={hash:url(),y:window.scrollY,id:a.closest('article').id};
    }
    const b=ev.target.closest('button');
    if (!b) return;
    if (b.hasAttribute('data-top')) {
      $('atQuery').focus({preventScroll:true});
      $('atForm').scrollIntoView({block:'start'}); return;
    }
    if (b.hasAttribute('data-reset') || b.hasAttribute('data-delq')) {
      if (b.hasAttribute('data-reset')) {keys.forEach(k=>chosen[k].clear()); openFacets.clear(); mobileFacet='parts';}
      $('atQuery').value=raw='';
      refresh(); $('atQuery').focus(); return;
    }
    if (b.dataset.switch) {
      mobileFacet=b.dataset.switch;
      showFilters();
      document.querySelector('#atFacets [data-switch="'+mobileFacet+'"]')?.focus({preventScroll:true});
      return;
    }
    if (b.hasAttribute('data-expand')) {
      const key=b.dataset.expand;
      if (openFacets.has(key)) openFacets.delete(key); else openFacets.add(key);
      showFilters();
      document.querySelector('#atFacets [data-expand="'+b.dataset.expand+'"]')?.focus({preventScroll:true}); return;
    }
    if (b.dataset.key) {
      const {key,val}=b.dataset, set=chosen[key];
      if (set.has(val)) set.delete(val); else set.add(val);
      refresh();
      const btn = [...$('atFacets').querySelectorAll('button')].find(t=>t.dataset.key===key && t.dataset.val===val);
      (btn && !btn.disabled && btn.getClientRects().length ? btn : $('atResults')).focus({preventScroll:true});
    }
  });
  $('atIntro').textContent = cases.length+' 個攤位，'+details.length+' 張細部。從一個構件，找到用法相近的攤位。';
  window.MarketAtlas = {route(id){
    $('atViewer')?.close();
    const prev = current;
    current=id||'';
    readState();
    $('atList').hidden=!!id;
    $('atSingle').hidden=!id;
    if (id) {
      showRecord(records.get(id));
      const h=$('atSingle').querySelector('h1');
      h.tabIndex=-1; h.focus({preventScroll:true});
    } else {
      showList();
      if (prev && lastList && url()===lastList.hash) {
        $(lastList.id)?.querySelector('a')?.focus({preventScroll:true});
        window.scrollTo({top:lastList.y,behavior:'instant'});
      }
      lastList=null;
    }
  }};
})();
