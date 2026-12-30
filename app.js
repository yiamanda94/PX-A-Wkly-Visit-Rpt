
const D=window.PXDATA;
const MOB=document.body.classList.contains('mob');
const S=D.stores,SM=Object.fromEntries(S.map(s=>[s.c,s])),PH=D.photos,NT=D.notes,M=D.meta,WK=M.weeks,WM=Object.fromEntries(WK.map(w=>[w.k,w]));
const $=s=>document.querySelector(s),esc=x=>String(x??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const so=o=>o.replace('營業所',''),md=d=>d.slice(5).replace('-','/'),WD='日一二三四五六',wd=d=>WD[new Date(d+'T00:00').getDay()];
const addD=(d,n)=>{const x=new Date(d+'T00:00');x.setDate(x.getDate()+n);return x.getFullYear()+'-'+String(x.getMonth()+1).padStart(2,'0')+'-'+String(x.getDate()).padStart(2,'0')};
const monOf=d=>{const x=new Date(d+'T00:00');return addD(d,-((x.getDay()+6)%7))};
const AST=['已到','未到'],BST=['達成','密集','密集風險','1次','未到'];
const TAG={'已到':'t-ok','達成':'t-ok','未到':'t-no','密集':'t-de','密集風險':'t-de','1次':'t-one','尚缺':'t-no'};
const tag=t=>`<span class="tag ${TAG[t]}">${t}</span>`;
// ---- 週別：A級看所選週；B級看當月、計到所選週週日（或資料截止日） ----
let W=WK[WK.length-1];
function wkDays(w){const a=[];for(let i=0;i<7;i++)a.push(addD(w.k,i));return a}
function inW(d,w){return d>=w.s&&d<=w.e}
function cut(w){return w.e<M.asofd?w.e:M.asofd}
function bStat(s,w){const ds=Object.keys(s.p).filter(d=>d<=cut(w)).sort();if(!ds.length)return '未到';if(ds.length===1)return '1次';
 if(new Set(ds.map(monOf)).size>=2)return '達成';return cut(w)>=M.mend?'密集':'密集風險'}
function stOf(s,w){if(s.lv==='A')return Object.keys(s.p).some(d=>inW(d,w))?'已到':'未到';return bStat(s,w)}
function moDays(s,w){return Object.keys(s.p).filter(d=>d<=cut(w)).sort()}
// ---- 查核（#015）：每家店每月至少 1 次；工作流程含「查核」且任務完成就算（含巡補任務附帶的查核）；同店同日只算 1 次 ----
function ckDays(s,w){const mo=M.mend.slice(0,7);return Object.entries(s.v||{}).filter(([d,L])=>d.startsWith(mo)&&d<=cut(w)&&L.some(x=>x[1].includes('查'))).map(([d])=>d).sort()}
function ckOf(s,w){return ckDays(s,w).length?'已查':'未查'}
function dgDays(s,w){const mo=M.mend.slice(0,7);return Object.entries(s.v||{}).filter(([d,L])=>d.startsWith(mo)&&d<=cut(w)&&L.some(x=>x[1].includes('督'))).length}
function wPh(c,w){return (PH[c]||[]).filter(x=>inW(x.d,w))}
function wNt(c,w){return (NT[c]||[]).filter(x=>inW(x.d,w))}
// ---- 狀態 ⇄ 網址 hash ----
const enc=st=>'#'+new URLSearchParams(Object.entries(st).filter(([k,v])=>v!==''&&v!=null)).toString();
const dec=h=>{const p=new URLSearchParams(h.replace(/^#/,''));const o={};p.forEach((v,k)=>o[k]=v);if(!o.v)o.v='home';if(!o.w||!WM[o.w])o.w=WK[WK.length-1].k;return o};
let CUR={v:'home',w:WK[WK.length-1].k};
function go(st){st={w:CUR.w,...st};const h=enc(st);if(h===location.hash)return;location.hash=h}
const ln=(n,st,cls='')=>n?`<button class="ln ${cls}" data-go='${esc(JSON.stringify(st))}'>${n}</button>`:`<span class="ln z">0</span>`;
// ---- 歷史堆疊（麵包屑） ----
const SS={get(){try{return sessionStorage.getItem('px_stk2')}catch(e){return null}},set(v){try{sessionStorage.setItem('px_stk2',v)}catch(e){}}};
let STK=JSON.parse(SS.get()||'[]');
function track(h){const i=STK.lastIndexOf(h);if(i>=0)STK=STK.slice(0,i+1);else STK.push(h);SS.set(JSON.stringify(STK))}
function label(st){const w=WM[st.w]||W,wl=w.short;
 if(st.v==='home')return '週總覽 '+wl;
 if(st.v==='list'){const a=[st.lv==='AB'?'A＋B級':st.lv==='B'?'B級':'A級'];if(st.ck)a.push('查核'+st.ck);if(st.o)a.push(so(st.o));if(st.d)a.push(md(st.d)+'到店');if(st.st)a.push(st.st);if(st.m)a.push(st.m);if(st.nt)a.push('有備註');return a.join('・')}
 if(st.v==='store')return (SM[st.c]||{}).n||st.c;
 if(st.v==='photos'){const a=['冰箱照'];if(st.d)a.push(md(st.d));if(st.o)a.push(so(st.o));return a.join('・')}
 if(st.v==='notes'){const a=['訪員備註'];if(st.o)a.push(so(st.o));return a.join('・')}
 if(st.v==='month'){const a=['月總覽'];if(st.o)a.push(so(st.o));if(st.lv)a.push(st.lv+'級');if(st.m)a.push(st.m);return a.join('・')}
 if(st.v==='rules')return '規則與假設';return st.v}
// ---- 篩選 ----
function sel(st){return S.filter(s=>{
 if(st.lv!=='AB'&&s.lv!==(st.lv||'A'))return false;
 if(st.ck&&ckOf(s,W)!==st.ck)return false;
 if(st.o&&s.o!==st.o)return false;
 if(st.m&&s.m!==st.m)return false;
 if(st.d&&!(s.p[st.d]))return false;
 if(st.nt&&!wNt(s.c,W).length)return false;
 if(st.st){const t=stOf(s,W);if(st.st==='尚缺'){if(!(t==='1次'||t==='未到'))return false}else if(t!==st.st)return false}
 return true})}
const pc=(a,b)=>b?(a/b*100).toFixed(1)+'%':'—';
// ---- 照片全螢幕（左右滑動切換） ----
let ZL=[],ZI=0;
function zShow(){const z=$('#zoom');if(!z)return;z.querySelector('img').src=ZL[ZI].src;z.querySelector('.zc').textContent=(ZI+1)+' / '+ZL.length+'　'+(ZL[ZI].closest('.pc')?.querySelector('.cap')?.innerText.replace(/\n/g,' ')||'')}
function zStep(k){ZI=(ZI+k+ZL.length)%ZL.length;zShow()}
function openZoom(im){ZL=[...document.querySelectorAll('.pc img')];ZI=ZL.indexOf(im);const z=document.createElement('div');z.id='zoom';
 z.innerHTML='<img alt=""><button class="zx" aria-label="關閉">✕</button><button class="zp" aria-label="上一張">‹</button><button class="zn" aria-label="下一張">›</button><div class="zc"></div>';
 let sx=null;z.addEventListener('touchstart',e=>{sx=e.touches[0].clientX},{passive:true});
 z.addEventListener('touchend',e=>{if(sx==null)return;const dx=e.changedTouches[0].clientX-sx;sx=null;if(Math.abs(dx)>40)zStep(dx<0?1:-1)});
 z.onclick=e=>{if(e.target.closest('.zp'))zStep(-1);else if(e.target.closest('.zn'))zStep(1);else if(e.target.closest('.zx')||e.target===z)z.remove()};
 document.body.appendChild(z);zShow()}
// ---- 手機版卡片 ----
function mOff(A,B,c){return '<div class="mo">'+[...M.offices,''].map(o=>{const a=A.filter(s=>!o||s.o===o),b=B.filter(s=>!o||s.o===o),ad=c(a,'已到'),oo=o||'';
 const nn=a.reduce((t,s)=>t+wNt(s.c,W).length,0),np=a.reduce((t,s)=>t+wPh(s.c,W).length,0),ab=a.concat(b),kd=ab.filter(s=>ckOf(s,W)==='已查').length;
 return `<div class="moc ${o?'':'tot'}"><div class="mh">${o?ln(so(o)+'營業所',{v:'list',lv:'A',o}):'<b>全部合計</b>'}<span class="mp">A級 ${pc(ad,a.length)}</span></div><div class="pbar w"><i style="width:${a.length?ad/a.length*100:0}%"></i></div>
 <div class="mr ma"><span class="k">A級</span>已到 ${ln(ad,{v:'list',lv:'A',o:oo,st:'已到'})} / ${ln(a.length,{v:'list',lv:'A',o:oo})}<span class="d">未到 ${ln(a.length-ad,{v:'list',lv:'A',o:oo,st:'未到'})}</span></div>
 <div class="mr mb"><span class="k">B級</span>達成 ${ln(c(b,'達成'),{v:'list',lv:'B',o:oo,st:'達成'})} / ${ln(b.length,{v:'list',lv:'B',o:oo})}<span class="d">1次 ${ln(c(b,'1次'),{v:'list',lv:'B',o:oo,st:'1次'})}・未到 ${ln(c(b,'未到'),{v:'list',lv:'B',o:oo,st:'未到'})}・密集 ${ln(c(b,'密集')+c(b,'密集風險'),{v:'list',lv:'B',o:oo,st:c(b,'密集')?'密集':'密集風險'})}</span></div>
 <div class="mr mk"><span class="k">查核</span>已查 ${ln(kd,{v:'list',lv:'AB',o:oo,ck:'已查'})} / ${ln(ab.length,{v:'list',lv:'AB',o:oo})}<span class="d">未查核 ${ln(ab.length-kd,{v:'list',lv:'AB',o:oo,ck:'未查'})}・督導 ${ab.reduce((t,s)=>t+dgDays(s,W),0)}</span></div>
 <div class="mr"><span class="k">本週</span>備註 ${ln(nn,{v:'notes',o:oo})}<span class="d">冰箱照 ${ln(np,{v:'photos',o:oo})}</span></div></div>`}).join('')+'</div>'}
function mList(L,isA){const days=wkDays(W);return '<div class="ml">'+L.map(s=>{const t=stOf(s,W),nt=wNt(s.c,W),ds=moDays(s,W),npx=wPh(s.c,W).length;
 return `<div class="mc" data-go='${esc(JSON.stringify({v:'store',c:s.c}))}'><div class="mt"><b>${esc(s.n)}</b>${tag(t)}</div><div class="ms">${so(s.o)}・${esc(s.m)}　12月 ${ds.length} 天${npx?`・📷 ${npx}`:''}・查核 ${ckDays(s,W).length?ckDays(s,W).length+' 次':'<b class="red">未查</b>'}</div>`+
 (isA?`<div class="md">${days.map(d=>`<span class="dot ${s.p[d]?'y':'n'}">${WD[new Date(d+'T00:00').getDay()]}</span>`).join('')}</div>`:`<div class="ms">${ds.map(md).join('、')||'12 月尚無巡補'}（${new Set(ds.map(monOf)).size} 週）</div>`)+
 (nt.length?`<div class="mn">📝 ${esc(nt[nt.length-1].t.replace(/\s+/g,' ').slice(0,60))}${nt.length>1?`（+${nt.length-1}）`:''}</div>`:'')+'</div>'}).join('')+'</div>'}
// ---- 畫面 ----
function vHome(){
 const A=S.filter(s=>s.lv==='A'),B=S.filter(s=>s.lv==='B'),c=(L,t)=>L.filter(s=>stOf(s,W)===t).length;
 const ad=c(A,'已到'),am=c(A,'未到'),bo=c(B,'達成'),bd=c(B,'密集'),br=c(B,'密集風險'),b1=c(B,'1次'),b0=c(B,'未到');
 const nn=A.reduce((t,s)=>t+wNt(s.c,W).length,0),np=A.reduce((t,s)=>t+wPh(s.c,W).length,0);
 const AB=S,ck=AB.filter(s=>ckOf(s,W)==='已查').length;
 let h=`<h2>${W.cur?'本週':''}全聯巡補進度　<span class="wl">${W.label}</span></h2><p class="lead">${W.cur?'進行中，':''}資料截至 ${M.asof}　·　A級看這一週、B級看 12 月累計到 ${md(cut(W))}　·　點任何底線數字或卡片可下鑽，用上方「← 返回上一步」回來</p>`;
 const K=(cls,t,v,s,st)=>`<div class="kpi ${cls}" data-go='${esc(JSON.stringify(st))}'><span class="go">→</span><div class="t">${t}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
 h+='<div class="kpis">'+
  K('bl','① A級週達成率',pc(ad,A.length),`${ln(ad,{v:'list',lv:'A',st:'已到'})} / ${ln(A.length,{v:'list',lv:'A'})} 家已到`,{v:'list',lv:'A',st:'已到'})+
  K('hl','② 未到 A 級點',am+' 家',W.cur?'週日前要補到':'這週沒有巡補紀錄',{v:'list',lv:'A',st:'未到'})+
  K('','③ B級12月達成',`${bo} / ${B.length}`,`達成率 ${pc(bo,B.length)}（累計到 ${md(cut(W))}）`,{v:'list',lv:'B',st:'達成'})+
  K('','④ B級密集',bd+' 家',`密集風險（待觀察）${ln(br,{v:'list',lv:'B',st:'密集風險'})} 家・月底定案`,{v:'list',lv:'B',st:bd?'密集':'密集風險'})+
  K('','⑤ B級尚缺',(b1+b0)+' 家',`只到1次 ${ln(b1,{v:'list',lv:'B',st:'1次'})}・未到 ${ln(b0,{v:'list',lv:'B',st:'未到'})}`,{v:'list',lv:'B',st:'尚缺'})+
  K('ck','⑥ 查核達成（12月）',`${ck} / ${AB.length}`,`達成率 ${pc(ck,AB.length)}・未查核 ${ln(AB.length-ck,{v:'list',lv:'AB',ck:'未查'})} 家`,{v:'list',lv:'AB',ck:'未查'})+'</div>';
 h+=`<div class="sub2">本週 A 級訪員備註 ${ln(nn,{v:'notes'})} 則　·　冰箱照 ${ln(np,{v:'photos'})} 張</div>`;
 h+='<h3>A 級每日到店家數</h3><div class="days">'+wkDays(W).map(d=>{const n=A.filter(s=>s.p[d]).length,f=d>M.asofd,out=!inW(d,W);
  return `<div class="day ${f||out?'fut':''}"><div class="w">${md(d)}（${wd(d)}）</div><div class="n">${out?'<small>非12月</small>':f?'—':ln(n,{v:'list',lv:'A',d})}</div></div>`}).join('')+'</div>';
 if(MOB){h+='<h3>營業所彙總</h3>'+mOff(A,B,c);return h}
 h+='<h3>營業所彙總</h3><div class="tw og"><table><thead><tr class="grp"><th class="c1"></th><th colspan="6" class="gA gs">A級　本週（'+W.short+'）</th><th colspan="7" class="gB gs">B級　12 月累計到 '+md(cut(W))+'</th><th colspan="5" class="gC gs">查核　12 月累計（每家每月 ≥1 次）</th></tr>'+
  '<tr><th class="c1">營業所</th><th class="n gs a">A級家數</th><th class="n a">已到</th><th class="n a">未到</th><th class="a">A級達成率</th><th class="n a">備註</th><th class="n a">冰箱照</th><th class="n gs b">B級家數</th><th class="n b">達成</th><th class="n b">密集</th><th class="n b">密集風險</th><th class="n b">1次</th><th class="n b">未到</th><th class="b">B級達成率</th><th class="n gs k">應查核</th><th class="n k">已查核</th><th class="n k">未查核</th><th class="k">查核達成率</th><th class="n k">督導跟訪</th></tr></thead><tbody>';
 const row=(o,lab,cls)=>{const a=A.filter(s=>!o||s.o===o),b=B.filter(s=>!o||s.o===o),ad=c(a,'已到'),bo=c(b,'達成'),ab=a.concat(b),kd=ab.filter(s=>ckOf(s,W)==='已查').length,dg=ab.reduce((t,s)=>t+dgDays(s,W),0);
  const np=a.reduce((t,s)=>t+wPh(s.c,W).length,0),nn=a.reduce((t,s)=>t+wNt(s.c,W).length,0),oo=o||'';
  return `<tr class="${cls}"><td class="c1">${o?ln(lab,{v:'list',lv:'A',o}):lab}</td><td class="n gs a">${ln(a.length,{v:'list',lv:'A',o:oo})}</td><td class="n a">${ln(ad,{v:'list',lv:'A',o:oo,st:'已到'})}</td><td class="n a">${ln(a.length-ad,{v:'list',lv:'A',o:oo,st:'未到'})}</td>
  <td class="a"><span class="pbar"><i style="width:${a.length?ad/a.length*100:0}%"></i></span>${pc(ad,a.length)}</td><td class="n a">${ln(nn,{v:'notes',o:oo})}</td><td class="n a">${ln(np,{v:'photos',o:oo})}</td>
  <td class="n gs b">${ln(b.length,{v:'list',lv:'B',o:oo})}</td>`+BST.map(t=>`<td class="n b">${ln(c(b,t),{v:'list',lv:'B',o:oo,st:t})}</td>`).join('')+
  `<td class="b"><span class="pbar pb"><i style="width:${b.length?bo/b.length*100:0}%"></i></span>${pc(bo,b.length)}</td>
  <td class="n gs k">${ln(ab.length,{v:'list',lv:'AB',o:oo})}</td><td class="n k">${ln(kd,{v:'list',lv:'AB',o:oo,ck:'已查'})}</td><td class="n k ${ab.length-kd?'red':''}">${ln(ab.length-kd,{v:'list',lv:'AB',o:oo,ck:'未查'})}</td>
  <td class="k"><span class="pbar pk"><i style="width:${ab.length?kd/ab.length*100:0}%"></i></span>${pc(kd,ab.length)}</td><td class="n k">${dg}</td></tr>`};
 h+=M.offices.map(o=>row(o,o,'')).join('')+row('','合計','tot')+'</tbody></table></div>';
 return h}
function chips(st,key,opts,cnt){return opts.map(([v,lab])=>{const n=cnt(v),on=(st[key]||'')===v;
 return `<button class="pill ${on?'on':''} ${n||on?'':'z'}" data-go='${esc(JSON.stringify({...st,[key]:v}))}'>${lab}<span class="c">${n}</span></button>`}).join('')}
const wDaysIn=()=>wkDays(W).filter(d=>inW(d,W)&&d<=M.asofd);
function vList(st){
 st.lv=st.lv||'A';const L=sel(st),isA=st.lv==='A',isAB=st.lv==='AB';
 let h=`<h2>${label(st)}　<span class="wl">${W.label}</span></h2><p class="lead">${isAB?'查核：每家店每月至少 1 次（連鎖超市A、B 都一樣）；累計到 '+md(cut(W)):isA?'A級每週至少 1 次（看所選週）':'B級 12 月 2 次、要分在不同週；同一週跑 2 次、之後整月沒再去＝密集（月底前標密集風險）；累計到 '+md(cut(W))}；同店同日多人只算 1 次</p>`;
 h+=`<div class="fl"><span class="lb">等級</span>`+[['A','A級'],['B','B級'],['AB','A＋B']].map(([l,t])=>`<button class="pill ${st.lv===l?'on':''}" data-go='${esc(JSON.stringify({v:'list',lv:l,o:st.o||'',ck:st.ck||''}))}'>${t}<span class="c">${sel({...st,lv:l,st:'',d:'',nt:''}).length}</span></button>`).join('')+'</div>';
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],v=>sel({...st,o:v}).length)+'</div>';
 if(!isAB){const SO=isA?AST:[...BST,'尚缺'];
 h+=`<div class="fl"><span class="lb">狀態</span>`+chips(st,'st',[['','全部'],...SO.map(t=>[t,t])],v=>sel({...st,st:v}).length)+'</div>'}
 h+=`<div class="fl"><span class="lb">查核</span>`+chips(st,'ck',[['','全部'],['已查','已查核'],['未查','未查核']],v=>sel({...st,ck:v}).length)+'</div>';
 if(isA){h+=`<div class="fl"><span class="lb">到店日</span>`+chips(st,'d',[['','整週'],...wDaysIn().map(d=>[d,md(d)+'('+wd(d)+')'])],v=>sel({...st,d:v}).length)+'</div>';
  h+=`<div class="fl"><span class="lb">備註</span>`+chips(st,'nt',[['','不限'],['1','有訪員備註']],v=>sel({...st,nt:v}).length)+'</div>'}
 if(st.m)h+=`<div class="fl"><span class="lb">負責人</span><button class="pill on" data-go='${esc(JSON.stringify({...st,m:''}))}'>${esc(st.m)} ✕</button></div>`;
 h+=`<div class="cnt">共 <b>${L.length}</b> 家　·　點列看門市明細，點負責人看他負責的店</div>`;
 if(!L.length)return h+'<div class="empty">目前條件下沒有門市</div>';
 if(MOB)return h+mList(L,isA);
 const days=wkDays(W);
 if(isA){h+='<div class="tw"><table><thead><tr><th class="c1">店名</th><th>營業所</th><th>負責人</th><th>狀態</th>'+days.map(d=>`<th>${md(d)}</th>`).join('')+'<th class="n">12月次數</th><th class="n">12月查核</th><th class="n">冰箱照</th><th>訪員備註（本週）</th><th>巡補人員</th></tr></thead><tbody>';
  h+=L.map(s=>{const wd_=days.filter(d=>s.p[d]),ppl=[...new Set(wd_.flatMap(d=>s.p[d]))].join('、'),nt=wNt(s.c,W);
   return `<tr class="rk" data-go='${esc(JSON.stringify({v:'store',c:s.c}))}'><td class="c1"><b>${esc(s.n)}</b></td><td>${so(s.o)}</td><td>${ln(esc(s.m),{v:'list',lv:'A',m:s.m,o:s.o})}</td><td>${tag(stOf(s,W))}</td>`+
   days.map(d=>`<td><span class="dot ${s.p[d]?'y':'n'}">${s.p[d]?'✓':'·'}</span></td>`).join('')+
   `<td class="n">${ln(moDays(s,W).length,{v:'store',c:s.c})}</td><td class="n ${ckDays(s,W).length?'':'red'}">${ckDays(s,W).length||'未查'}</td><td class="n">${ln(wPh(s.c,W).length,{v:'store',c:s.c})}</td><td class="ntc">${nt.length?'📝 '+esc(nt[nt.length-1].t.replace(/\s+/g,' ').slice(0,28))+(nt.length>1?` <small>(+${nt.length-1})</small>`:''):''}</td><td>${esc(ppl)}</td></tr>`}).join('')}
 else{h+=`<div class="tw"><table><thead><tr><th class="c1">店名</th>${isAB?'<th>等級</th>':''}<th>營業所</th><th>負責人</th><th>狀態</th><th class="n">到店天數</th><th class="n">巡補週數</th><th>12月到店日期</th><th class="n">12月查核</th><th>查核日期</th></tr></thead><tbody>`;
  h+=L.map(s=>{const ds=moDays(s,W),kd=ckDays(s,W);return `<tr class="rk" data-go='${esc(JSON.stringify({v:'store',c:s.c}))}'><td class="c1"><b>${esc(s.n)}</b></td>${isAB?`<td>${s.lv}</td>`:''}<td>${so(s.o)}</td><td>${ln(esc(s.m),{v:'list',lv:st.lv,m:s.m,o:s.o})}</td><td>${tag(stOf(s,W))}</td><td class="n">${ln(ds.length,{v:'store',c:s.c})}</td><td class="n">${new Set(ds.map(monOf)).size}</td><td>${ds.map(md).join('、')||'—'}</td><td class="n ${kd.length?'':'red'}">${kd.length||'未查'}</td><td>${kd.map(md).join('、')||'—'}</td></tr>`}).join('')}
 return h+'</tbody></table></div>'}
function ntBlock(L,withStore){return L.length?'<div class="ntl">'+L.map(x=>`<div class="nt"><div class="nh"><b>${md(x.d)}（${wd(x.d)}）</b>${withStore?' '+ln(esc(SM[x.c].n),{v:'store',c:x.c})+'・'+so(SM[x.c].o):''}・${esc(x.m)}</div><div class="nb">${esc(x.t).replace(/\n/g,'<br>')}</div></div>`).join('')+'</div>':'<div class="empty">沒有訪員備註</div>'}
function vStore(st){const s=SM[st.c];if(!s)return '<div class="empty">找不到這家店</div>';
 const t=stOf(s,W),ds=moDays(s,W);
 let h=`<h2>${esc(s.n)}</h2><p class="lead">${s.lv}級　·　${tag(t)}（${W.label}）　·　${so(s.o)}營業所　·　負責人 ${ln(esc(s.m),{v:'list',lv:s.lv,m:s.m,o:s.o})}</p><div class="sc"><div class="box"><dl>
 <dt>店家代碼</dt><dd>${esc(s.c)}</dd><dt>營業所</dt><dd>${ln(esc(s.o),{v:'list',lv:s.lv,o:s.o})}</dd><dt>負責人</dt><dd>${esc(s.m)}</dd><dt>地址</dt><dd>${esc(s.a)}</dd>
 <dt>12月查核</dt><dd>${ckDays(s,W).length?ckDays(s,W).length+' 次（'+ckDays(s,W).map(md).join('、')+'）':'<b class="red">未查核</b>（每月至少 1 次）'}</dd><dt>12月到店</dt><dd>${ds.length} 天${s.lv==='B'?`（分布在 ${new Set(ds.map(monOf)).size} 週）`:''}</dd></dl></div><div class="box"><b>這週到店（${W.label}）</b><div class="wk" style="margin-top:10px">`+
 wkDays(W).map(d=>`<div class="${s.p[d]?'y':''}">${md(d)}（${wd(d)}）<b>${s.p[d]?'✓':'—'}</b>${s.p[d]?esc(s.p[d].join('、')):''}</div>`).join('')+'</div></div></div>';
 const AN=(NT[s.c]||[]).filter(x=>x.d<=cut(W));
 h+=`<h3>訪員備註（12 月，${AN.length} 則）</h3>`+ntBlock(AN.slice().reverse().map(x=>({...x,c:s.c})),false);
 h+='<h3>12 月到店紀錄</h3><div class="box"><ul class="vl">'+(ds.length?ds.map((d,i)=>{let g='';if(i){const n=(new Date(d)-new Date(ds[i-1]))/864e5;g=`<span class="gap">距上次 ${n} 天</span>`}
  return `<li><b>${md(d)}（${wd(d)}）</b><span>${esc(s.p[d].join('、'))}</span>${g}</li>`}).join(''):'<li>12 月尚無巡補紀錄</li>')+'</ul></div>'+
  (t==='密集風險'?'<p class="lead" style="margin-top:10px">⚠ 12 月的巡補都在同一週；若到月底都沒再去，會判定為「密集」。</p>':t==='密集'?'<p class="lead" style="margin-top:10px">⚠ 12 月的巡補都集中在同一週，之後整月沒再巡補＝密集。</p>':'');
 const P=(PH[s.c]||[]).filter(x=>x.d<=cut(W)).slice().reverse();h+=`<h3>12 月啤酒冰箱照（${P.length}）</h3>`;
 h+=P.length?'<div class="ph">'+P.map(x=>`<div class="pc ${inW(x.d,W)?'':'old'}"><div class="im"><img loading="lazy" src="${esc(x.f)}"></div><div class="cap">${md(x.d)}（${wd(x.d)}）・${esc(x.m)}</div></div>`).join('')+'</div>'
  :`<div class="empty">12 月沒有這家店的冰箱照${ds.length?'（有到店，但該日的巡補回報 Excel 未附冰箱照）':''}</div>`;
 return h}
function vPhotos(st){const all=[];Object.entries(PH).forEach(([c,L])=>L.forEach(x=>{if(inW(x.d,W))all.push({...x,c,s:SM[c]})}));
 const f=(o,d)=>all.filter(x=>x.s&&(!o||x.s.o===o)&&(!d||x.d===d));const L=f(st.o,st.d);
 let h=`<h2>${label(st)}　<span class="wl">${W.label}</span></h2><p class="lead">取自業務王「全聯社」巡補回報 Excel 內嵌的「啤酒」冰箱陳列照片，未逐張下載原圖。</p>`;
 h+=`<div class="fl"><span class="lb">日期</span>`+chips(st,'d',[['','整週'],...wDaysIn().map(d=>[d,md(d)+'('+wd(d)+')'])],v=>f(st.o,v).length)+'</div>';
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],v=>f(v,st.d).length)+'</div>';
 h+=`<div class="cnt">共 <b>${L.length}</b> 張</div>`;
 const G={};L.forEach(x=>{const k=x.c+'|'+x.d;(G[k]=G[k]||[]).push(x)});
 const ks=Object.keys(G).sort((a,b)=>a.split('|')[1].localeCompare(b.split('|')[1])||M.offices.indexOf(G[a][0].s.o)-M.offices.indexOf(G[b][0].s.o));
 return h+(ks.length?'<div class="ph">'+ks.map(k=>{const g=G[k],s=g[0].s,n=(NT[s.c]||[]).filter(x=>x.d===g[0].d);return `<div class="pc"><div class="im">${g.map(x=>`<img loading="lazy" src="${esc(x.f)}">`).join('')}</div><div class="cap">${ln(esc(s.n),{v:'store',c:s.c})}<br>${md(g[0].d)}（${wd(g[0].d)}）・${so(s.o)}・${esc([...new Set(g.map(x=>x.m))].join('、'))}${n.length?`<div class="pn">📝 ${esc(n.map(x=>x.t).join('／'))}</div>`:''}</div></div>`}).join('')+'</div>':'<div class="empty">此條件沒有照片</div>')}
function vNotes(st){const all=[];Object.entries(NT).forEach(([c,L])=>L.forEach(x=>{if(inW(x.d,W)&&SM[c]&&(!st.o||SM[c].o===st.o))all.push({...x,c})}));
 all.sort((a,b)=>b.d.localeCompare(a.d)||M.offices.indexOf(SM[a.c].o)-M.offices.indexOf(SM[b.c].o));
 let h=`<h2>${label(st)}　<span class="wl">${W.label}</span></h2><p class="lead">訪員在巡補回報「備註」欄寫的事項（缺貨、下單、在途…），點店名看門市明細。</p>`;
 const cnt=o=>{let n=0;Object.entries(NT).forEach(([c,L])=>L.forEach(x=>{if(inW(x.d,W)&&SM[c]&&(!o||SM[c].o===o))n++}));return n};
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],cnt)+'</div>';
 return h+`<div class="cnt">共 <b>${all.length}</b> 則</div>`+ntBlock(all,true)}
// ---- 月總覽（v1.3）：每列一家門市，欄＝當月日期，格子＝誰去、做什麼 ----
const ACT={督:'督導跟訪',巡:'全聯社巡補回報',查:'全聯社查核',到:'只有到站打卡＋必填問卷'};
const MOS=[...new Set(S.flatMap(s=>Object.keys(s.v||{}).map(d=>d.slice(0,7))))].sort();
function moDaysOf(mo){const [y,m]=mo.split('-').map(Number),n=new Date(y,m,0).getDate(),a=[];for(let i=1;i<=n;i++)a.push(mo+'-'+String(i).padStart(2,'0'));return a}
function vIn(s,mo,m){return Object.entries(s.v||{}).filter(([d])=>d.startsWith(mo)).map(([d,L])=>[d,m?L.filter(x=>x[0]===m):L]).filter(([d,L])=>L.length)}
function mSel(st,mo){return S.filter(s=>(!st.lv||s.lv===st.lv)&&(!st.o||s.o===st.o)&&(!st.m||s.m===st.m||vIn(s,mo,st.m).length))}
function mCell(L,narrow){return L.map(([m,c])=>`<span class="ac">${c.split('').map(k=>`<i class="k-${k}">${k}</i>`).join('')}${narrow?'':`<small>${esc(m)}</small>`}</span>`).join('')}
function vMonth(st){
 const mo=st.mo&&MOS.includes(st.mo)?st.mo:MOS[MOS.length-1];if(!mo)return '<div class="empty">沒有資料</div>';
 const days=moDaysOf(mo),L=mSel(st,mo),mm=+mo.slice(5),TD=M.asofd;
 const ppl={};S.filter(s=>(!st.lv||s.lv===st.lv)&&(!st.o||s.o===st.o)).forEach(s=>{const set=new Set(vIn(s,mo,'').flatMap(([d,L])=>L.map(x=>x[0])));set.add(s.m);set.forEach(m=>{if(m)ppl[m]=(ppl[m]||0)+1})});
 if(st.m&&!(st.m in ppl))ppl[st.m]=0;
 const pk=Object.keys(ppl).sort((a,b)=>a.localeCompare(b,'zh-Hant')),sj=esc(JSON.stringify(st));
 const selM=`<select class="msel" data-k="m" data-st='${sj}'><option value="">全部訪員（${pk.length} 人）</option>`+pk.map(m=>`<option value="${esc(m)}" ${st.m===m?'selected':''}>${esc(m)}（${ppl[m]} 家）</option>`).join('')+'</select>';
 let h=`<div class="mfl"><h2>月總覽　<span class="wl">${mo.slice(0,4)} 年 ${mm} 月</span></h2><p class="lead">每列一家門市，日期由左到右；格子顯示那天去的訪員與工作（同一天 2 位以上訪員都列出）。資料截至 ${M.asof}　·　點格子看門市明細</p>`;
 h+='<div class="lgd">'+Object.entries(ACT).map(([k,t])=>`<span><i class="k-${k}">${k}</i>${t}</span>`).join('')+'<span class="lgn">一格多字＝同一人同一天做了多項，例如「巡查」「督巡查」</span></div>';
 if(MOS.length>1)h+=`<div class="fl"><span class="lb">月份</span>`+MOS.map(x=>`<button class="pill ${x===mo?'on':''}" data-go='${esc(JSON.stringify({...st,mo:x}))}'>${+x.slice(5)}月</button>`).join('')+'</div>';
 h+=`<div class="fl"><span class="lb">營業所</span>`+chips(st,'o',[['','全部'],...M.offices.map(o=>[o,so(o)])],v=>mSel({...st,o:v},mo).length)+'</div>';
 h+=`<div class="fl"><span class="lb">等級</span>`+chips(st,'lv',[['','全部'],['A','A級點'],['B','B級點']],v=>mSel({...st,lv:v},mo).length)+'</div>';
 h+=`<div class="fl"><span class="lb">訪員</span>${selM}</div>`;
 h+=`<div class="cnt">共 <b>${L.length}</b> 家${st.m?`　·　只顯示 ${esc(st.m)} 的紀錄（他負責或去過的店）`:''}</div></div>`;
 // 捲動後出現的單行吸頂工具列
 h+=`<div class="mbar"><b>月總覽 ${mm}月</b><select data-k="o" data-st='${sj}'>`+[['','全部營業所'],...M.offices.map(o=>[o,so(o)])].map(([v,t])=>`<option value="${esc(v)}" ${(st.o||'')===v?'selected':''}>${t}（${mSel({...st,o:v},mo).length}）</option>`).join('')+'</select>'+
  `<select data-k="lv" data-st='${sj}'>`+[['','全部等級'],['A','A級點'],['B','B級點']].map(([v,t])=>`<option value="${v}" ${(st.lv||'')===v?'selected':''}>${t}（${mSel({...st,lv:v},mo).length}）</option>`).join('')+'</select>'+selM.replace('class="msel"','class="msel ms2"')+
  `<span class="mlg">${Object.keys(ACT).map(k=>`<i class="k-${k}">${k}</i>${k==='督'?'督導':k==='巡'?'巡補':k==='查'?'查核':'到店'}`).join(' ')}</span><span class="mbc">共 ${L.length} 家</span></div>`;
 if(!L.length)return h+'<div class="empty">目前條件下沒有門市</div>';
 const xc=s=>vIn(s,mo,st.m).filter(([d,L])=>L.some(x=>x[1].includes('巡'))).length,kc=s=>vIn(s,mo,'').filter(([d,L])=>L.some(x=>x[1].includes('查'))).length;
 const cls=d=>{const g=new Date(d+'T00:00').getDay();return (g===0||g===6?'we ':'')+(d>TD?'fu ':'')+(d===TD?'tdy':'')};
 const goS=(s,d)=>esc(JSON.stringify({v:'store',c:s.c,w:monOf(d)}));
 const fab=`<div class="fab">${MOB?'':'<button class="fb-today" title="把表格捲到資料截止日">📍 跳至今日</button>'}<button class="fb-top">↑ 回到頂部</button></div>`;
 if(MOB){return h+'<div class="ml">'+L.map(s=>{const V=Object.fromEntries(vIn(s,mo,st.m)),pad=(new Date(days[0]+'T00:00').getDay()+6)%7;
  return `<div class="mc mcal"><div class="mt"><b>${ln(esc(s.n),{v:'store',c:s.c})}</b><span class="tag t-one">${s.lv}級</span></div><div class="ms">${so(s.o)}・${esc(s.m)}　巡補 ${xc(s)} 天・查核 ${kc(s)?kc(s)+' 次':'<b class="red">未查</b>'}</div><div class="cal">`+
  '一二三四五六日'.split('').map(x=>`<b>${x}</b>`).join('')+'<span></span>'.repeat(pad)+days.map(d=>`<span class="${cls(d)} ${V[d]?'has':''}" ${V[d]?`data-go='${goS(s,d)}'`:''}><em>${+d.slice(8)}</em>${V[d]?mCell(V[d],true):''}</span>`).join('')+'</div>'+
  (Object.keys(V).length?'<div class="ms">'+Object.entries(V).map(([d,L])=>`${md(d)} `+L.map(x=>esc(x[0])+x[1]).join('、')).join('　')+'</div>':'')+'</div>'}).join('')+'</div>'+fab}
 h+='<div class="tw mtab"><table><thead><tr><th class="sl sl1">店名</th><th class="sl sl2">營業所</th><th class="sl sl3">等級</th><th class="sl sl4">負責人</th>'+days.map((d,i)=>`<th class="dc ${cls(d)}" data-i="${i}">${+d.slice(8)}<br><small>${d===TD?'截止':wd(d)}</small></th>`).join('')+`<th class="n sr sr2">${mm}月巡補</th><th class="n sr sr1">${mm}月查核</th></tr></thead><tbody>`;
 h+=L.map(s=>{const V=Object.fromEntries(vIn(s,mo,st.m));return `<tr><td class="sl sl1">${ln('<b>'+esc(s.n)+'</b>',{v:'store',c:s.c})}</td><td class="sl sl2">${so(s.o)}</td><td class="sl sl3">${s.lv}</td><td class="sl sl4">${esc(s.m)}</td>`+
  days.map((d,i)=>`<td class="dc ${cls(d)} ${V[d]?'has':''}" data-i="${i}" ${V[d]?`data-go='${goS(s,d)}' title="${md(d)} ${esc(V[d].map(x=>x[0]+' '+x[1]).join('、'))}"`:''}>${V[d]?mCell(V[d]):''}</td>`).join('')+`<td class="n sr sr2">${xc(s)}</td><td class="n sr sr1 ${kc(s)?'':'red'}">${kc(s)||'未查'}</td></tr>`}).join('');
 return h+'</tbody></table></div>'+fab}
// 月總覽畫好之後：吸頂工具列、左右凍結欄陰影、十字準星
function mInit(){
 const top=$('.top');document.documentElement.style.setProperty('--toph',(top?top.offsetHeight:0)+'px');
 const fl=$('.mfl'),bar=$('.mbar');
 const tg=fl&&(fl.querySelector('.msel')||fl).closest('.fl')||fl;if(tg&&bar&&'IntersectionObserver' in window){const io=new IntersectionObserver(es=>es.forEach(e=>bar.classList.toggle('show',e.intersectionRatio<1&&e.boundingClientRect.top<(top?top.offsetHeight:0)+4)),{threshold:[0,1],rootMargin:`-${top?top.offsetHeight:0}px 0px 0px 0px`});io.observe(tg)}
 const tw=$('.mtab');if(!tw)return;
 const sh=()=>{tw.classList.toggle('scl',tw.scrollLeft>2);tw.classList.toggle('scr',tw.scrollLeft+tw.clientWidth<tw.scrollWidth-2)};tw.addEventListener('scroll',sh,{passive:true});sh();
 let hc=null;const tb=tw.querySelector('table');
 tw.addEventListener('mouseover',e=>{const c=e.target.closest('td.dc,th.dc');const i=c?c.dataset.i:null;if(i===hc)return;
  if(hc!=null)tb.querySelectorAll(`[data-i="${hc}"]`).forEach(x=>x.classList.remove('hc'));hc=i;if(i!=null)tb.querySelectorAll(`[data-i="${i}"]`).forEach(x=>x.classList.add('hc'))});
 tw.addEventListener('mouseleave',()=>{if(hc!=null)tb.querySelectorAll(`[data-i="${hc}"]`).forEach(x=>x.classList.remove('hc'));hc=null});
}
function mToday(){const tw=$('.mtab'),c=tw&&tw.querySelector('th.tdy');if(!c){window.scrollTo({top:0});return}
 const lw=[...tw.querySelectorAll('thead th.sl')].reduce((t,x)=>t+x.offsetWidth,0),rw=[...tw.querySelectorAll('thead th.sr')].reduce((t,x)=>t+x.offsetWidth,0);
 tw.scrollTo({left:c.offsetLeft-lw-(tw.clientWidth-lw-rw-c.offsetWidth)/2,behavior:'smooth'});
 const r=tw.getBoundingClientRect(),th=parseInt(getComputedStyle(document.documentElement).getPropertyValue('--toph'))||0;if(r.top<th||r.top>innerHeight*.6)window.scrollTo({top:scrollY+r.top-th-60,behavior:'smooth'})}
function vRules(){return '<h2>規則與假設</h2><div class="note"><ul>'+M.rules.map(r=>`<li>${r}</li>`).join('')+'</ul></div>'+
 ((M.versions||[]).length?'<h3 id="vlog">版本紀錄</h3><div class="tw vlog"><table><thead><tr><th class="c1">序號</th><th>日期</th><th>改了什麼</th></tr></thead><tbody>'+M.versions.map(v=>`<tr><td class="c1"><b>${esc(v.s)}</b></td><td>${esc(v.d)}</td><td class="vn">${esc(v.n)}</td></tr>`).join('')+'</tbody></table></div>':'')}
function render(){const st=dec(location.hash);CUR=st;W=WM[st.w];track(location.hash||enc(st));
 const V={home:vHome,month:vMonth,list:vList,store:vStore,photos:vPhotos,notes:vNotes,rules:vRules}[st.v]||vHome;$('main').innerHTML=V(st);
 document.querySelectorAll('.nav button').forEach(b=>b.classList.toggle('on',b.dataset.v===st.v&&(st.v==='month'||((b.dataset.st||'')===(st.st||'')&&(!b.dataset.lv||b.dataset.lv===(st.lv||'A'))))));
 document.querySelectorAll('.wsel button').forEach(b=>b.classList.toggle('on',b.dataset.w===st.w));
 const wb=$('.wsel');if(wb)wb.parentElement.style.display=st.v==='month'?'none':'';
 $('.back').disabled=STK.length<2;
 $('.crumb').innerHTML=STK.map((h,i)=>i===STK.length-1?`<b>${esc(label(dec(h)))}</b>`:`<a data-i="${i}">${esc(label(dec(h)))}</a>`).join('<i>›</i>');
 window.scrollTo(0,0);if(st.v==='month')mInit()}
document.addEventListener('click',e=>{
 const im=e.target.closest('.pc img');if(im){openZoom(im);return}
 if(e.target.closest('.fb-top')){window.scrollTo({top:0,behavior:'smooth'});const tw=$('.mtab');if(tw)tw.scrollTo({top:0});return}
 if(e.target.closest('.fb-today')){mToday();return}
 const a=e.target.closest('.crumb a');if(a){const i=+a.dataset.i;history.go(i-(STK.length-1));return}
 const ws=e.target.closest('.wsel button');if(ws){go({...CUR,w:ws.dataset.w,d:''});return}
 const nv=e.target.closest('.nav button');if(nv){go({v:nv.dataset.v,lv:nv.dataset.lv||'',st:nv.dataset.st||''});return}
 const g=e.target.closest('[data-go]');if(g){e.stopPropagation();go(JSON.parse(g.dataset.go))}});
document.addEventListener('change',e=>{const s=e.target.closest('select[data-st]');if(s)go({...JSON.parse(s.dataset.st),[s.dataset.k||'m']:s.value})});
$('.back').onclick=()=>{if(STK.length>1)history.back()};
$('.brand').onclick=()=>go({v:'home'});
if($('.vp'))$('.vp').onclick=()=>go({v:'rules'});
document.addEventListener('keydown',e=>{const z=$('#zoom');if(z&&e.key==='ArrowRight')zStep(1);else if(z&&e.key==='ArrowLeft')zStep(-1);else if(e.key==='Escape'){if(z)z.remove();else if(STK.length>1)history.back()}});
window.addEventListener('hashchange',render);
if(!location.hash){STK=[];history.replaceState(null,'',enc(CUR))}render();
