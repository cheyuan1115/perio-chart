'use strict';
const UPPER = [18,17,16,15,14,13,12,11,21,22,23,24,25,26,27,28];
const LOWER = [48,47,46,45,44,43,42,41,31,32,33,34,35,36,37,38];
const SURF  = t => (t >= 21 && t <= 38) ? ['M','C','D'] : ['D','C','M']; // 表格一律由患者右側排到左側
const KEY = 'plaque-chart-state-v1';
const $ = id => document.getElementById(id);

let S = null;
const blank = () => ({ filename:'', fileB64:'', patient:{}, missing:[], cur:0, view:'plaque',
                       furcation:{}, A:emptyA(),
                       visits:[0,1,2].map(() => ({doctor:'', date:'', marks:[]})) });

/* ---------- 存取 ---------- */
function save(){ try{ localStorage.setItem(KEY, JSON.stringify(S)); }catch(e){} }
function load(){
  try{
    const r = localStorage.getItem(KEY); if(!r) return null;
    const o = JSON.parse(r);
    o.view = o.view || 'plaque'; o.furcation = o.furcation || {}; o.A = o.A || emptyA();
    o.A.stats = o.A.stats || {auto:true, denom:'deep', total:'', deep:'', improved:'', rate:''};
    return o;
  }catch(e){ return null; }
}

/* ---------- 讀檔 ---------- */
function readFile(f){
  const fr = new FileReader();
  fr.onload = async () => {
    const b64 = fr.result.split(',')[1];
    $('loadmsg').className = 'msg'; $('loadmsg').textContent = '讀取中…';
    try{
      const r = await fetch('/api/parse', {method:'POST', headers:{'Content-Type':'application/json'},
                                           body: JSON.stringify({file:b64})});
      const d = await r.json();
      if(d.error) throw new Error(d.error);
      S = blank();
      S.filename = f.name; S.fileB64 = b64; S.patient = d.patient; S.missing = d.missing;
      S.furcation = d.furcation || {};
      if(d.chartA){ const a = emptyA(); Object.assign(a, d.chartA);
                    a.stats = Object.assign(emptyA().stats, d.chartA.stats || {}); S.A = a; }
      d.visits.forEach((v,i) => { S.visits[i].doctor = v.doctor||''; S.visits[i].date = v.date||'';
                                  S.visits[i].marks = v.marks||[]; });
      start();
    }catch(err){
      $('loadmsg').className = 'msg err';
      $('loadmsg').textContent = '讀不到這個檔：' + err.message + '（要原本那張「牙菌斑控制紀錄表」的 xlsx）';
    }
  };
  fr.readAsDataURL(f);
}

/* ---------- 畫面 ---------- */
function start(){
  $('loader').classList.add('hide'); $('work').classList.remove('hide');
  const p = S.patient;
  $('pt').innerHTML = [['姓名',p.name],['身分證',p.id],['性別',p.sex],['年齡',p.age],['檔案',S.filename]]
      .filter(x => x[1]).map(x => `${x[0]} <b>${esc(String(x[1]))}</b>`).join('');
  buildGrid('upper', UPPER, 'Buccal', 'Palatal');
  buildGrid('lower', LOWER, 'Linqual', 'Buccal', true);
  buildA();
  renderTabs(); renderAll(); showView(); save();
}
const esc = s => s.replace(/[<>&]/g, c => ({'<':'&lt;','>':'&gt;','&':'&amp;'}[c]));

function buildGrid(id, teeth, outerLbl, innerLbl, lowerArch){
  const g = $(id); g.innerHTML = '';
  const surfRow = (side, label) => {
    g.appendChild(el('div','rl',label));
    teeth.forEach(t => SURF(t).forEach(s => {
      const c = el('div','cell'); c.dataset.k = `${t}|${side}|${s}`; c.dataset.t = t;
      c.title = `${t}　${side==='B'?'頰側':(lowerArch?'舌側':'腭側')}　${({M:'近心',C:'中央',D:'遠心'})[s]}`;
      g.appendChild(c);
    }));
  };
  // 上顎：頰側在上、腭側在下；下顎：舌側在上、頰側在下
  surfRow(lowerArch ? 'I' : 'B', outerLbl);
  g.appendChild(el('div','rl','Tooth'));
  teeth.forEach(t => { const d = el('div','tn', String(t)); d.dataset.tooth = t; g.appendChild(d); });
  surfRow(lowerArch ? 'B' : 'I', innerLbl);
}
function el(tag, cls, txt){ const d = document.createElement(tag); d.className = cls||''; if(txt!=null) d.textContent = txt; return d; }

function renderTabs(){
  const tabs = $('tabs'); tabs.innerHTML = '';
  S.visits.forEach((v,i) => {
    const b = el('button', 'tab' + (i===S.cur ? ' on' : ''), `第 ${i+1} 次`);
    if(v.date || v.marks.length) b.innerHTML += '<span class="dot"></span>';
    b.onclick = () => { S.cur = i; renderTabs(); renderAll(); save(); };
    tabs.appendChild(b);
  });
}

function renderAll(){
  const v = S.visits[S.cur], gone = new Set(S.missing), mk = new Set(v.marks);
  $('doctor').value = v.doctor; $('date').value = v.date;
  document.querySelectorAll('.tn').forEach(d => d.classList.toggle('gone', gone.has(+d.dataset.tooth)));
  document.querySelectorAll('.cell').forEach(c => {
    const out = gone.has(+c.dataset.t);
    c.classList.toggle('off', out);
    c.classList.toggle('on', !out && mk.has(c.dataset.k));
  });
  const present = 32 - S.missing.length, tot = present * 6;
  const n = v.marks.filter(k => !gone.has(+k.split('|')[0])).length;
  $('n').textContent = n; $('tot').textContent = tot; $('teeth').textContent = present;
  $('pct').textContent = tot ? (n/tot*100).toFixed(1) : '0.0';
  renderTabs();
}

/* ---------- 操作 ---------- */
let painting = null, armed = false;
function apply(c){
  if(painting === null || c.classList.contains('off')) return;
  const v = S.visits[S.cur], k = c.dataset.k, i = v.marks.indexOf(k);
  if(painting && i < 0) v.marks.push(k);
  if(!painting && i >= 0) v.marks.splice(i,1);
  c.classList.toggle('on', painting);
  disarm(); renderAll();
}
document.addEventListener('pointerdown', e => {
  const c = e.target.closest('.cell');
  if(c){ e.preventDefault(); painting = !c.classList.contains('on'); lastPt = {x:e.clientX, y:e.clientY}; apply(c); save(); return; }
  const t = e.target.closest('.tn');
  if(t){
    const n = +t.dataset.tooth, i = S.missing.indexOf(n);
    i < 0 ? S.missing.push(n) : S.missing.splice(i,1);
    renderAll(); renderA(); save();
  }
});
let lastPt = null;
document.addEventListener('pointermove', e => {
  if(painting === null || e.buttons !== 1) return;
  // 滑太快時中間的格子會被跳過 → 沿途補點
  const a = lastPt || {x:e.clientX, y:e.clientY}, dx = e.clientX - a.x, dy = e.clientY - a.y;
  const steps = Math.max(1, Math.ceil(Math.hypot(dx, dy) / 5));
  for(let i = 1; i <= steps; i++){
    const el = document.elementFromPoint(a.x + dx*i/steps, a.y + dy*i/steps);
    if(el && el.classList.contains('cell')) apply(el);
  }
  lastPt = {x:e.clientX, y:e.clientY};
});
document.addEventListener('pointerup', () => { if(painting !== null){ painting = null; lastPt = null; save(); } });

$('doctor').oninput = e => { S.visits[S.cur].doctor = e.target.value; save(); };
$('date').oninput   = e => { S.visits[S.cur].date   = e.target.value; renderTabs(); save(); };
$('today').onclick  = () => {
  const d = new Date();
  $('date').value = `${d.getFullYear()-1911}.${String(d.getMonth()+1).padStart(2,'0')}.${String(d.getDate()).padStart(2,'0')}`;
  $('date').dispatchEvent(new Event('input'));
};
$('clear').onclick = () => { S.visits[S.cur].marks = []; renderAll(); save(); };
$('all').onclick   = () => {
  const gone = new Set(S.missing), m = [];
  [...UPPER,...LOWER].forEach(t => { if(!gone.has(t)) ['B','I'].forEach(s => SURF(t).forEach(x => m.push(`${t}|${s}|${x}`))); });
  S.visits[S.cur].marks = m; renderAll(); save();
};
$('copy').onclick = () => {
  if(S.cur === 0) return say('第 1 次沒有上一次可以複製。', true);
  S.visits[S.cur].marks = S.visits[S.cur-1].marks.slice();
  renderAll(); save(); say('已複製第 ' + S.cur + ' 次的結果，再改動有變化的地方就好。');
};
function disarm(){ armed = false; }
function say(t, bad){ $('msg').className = 'msg' + (bad ? ' err' : ''); $('msg').textContent = t; }

/* ---------- 匯出 ---------- */
$('export').onclick = async () => {
  const gone = new Set(S.missing);
  const visits = S.visits.map(v => {
    const marks = {};
    v.marks.forEach(k => { const [t,side,s] = k.split('|');
      if(gone.has(+t)) return;
      marks[t] = marks[t] || {B:'', I:''}; marks[t][side] += s; });
    return {doctor:v.doctor, date:v.date, marks};
  });
  const hasA = S.A.pre.date || S.A.post.date || Object.keys(S.A.pd).length;
  if(!visits.some(v => v.date) && !hasA) return say('至少要填一次的執行日期，沒有日期的區塊會留白。', true);
  // 有日期卻一面都沒標 → 會寫成 0%，先攔一次
  const zero = visits.map((v,i) => (v.date && !Object.keys(v.marks).length) ? i+1 : 0).filter(Boolean);
  if(zero.length && !armed){
    armed = true;
    return say(`第 ${zero.join('、')} 次有填日期但一面都沒標，匯出後那幾次會記成 0%。確定的話再按一次「匯出 xlsx」。`, true);
  }
  armed = false;
  say('產生中…');
  try{
    const r = await fetch('/api/fill', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({file:S.fileB64, filename:S.filename, missing:S.missing, visits, chartA:S.A})});
    const d = await r.json();
    if(d.error) throw new Error(d.error);
    const a = document.createElement('a');
    a.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,' + d.file;
    a.download = d.filename; a.click();
    say(`已匯出 ${d.filename}（${d.summary}）`);
  }catch(err){ say('匯出失敗：' + err.message, true); }
};

/* ---------- 起動 ---------- */
$('drop').onclick = () => $('file').click();
$('file').onchange = e => { if(e.target.files[0]) readFile(e.target.files[0]); };
['dragenter','dragover'].forEach(ev => $('drop').addEventListener(ev, e => { e.preventDefault(); $('drop').classList.add('hot'); }));
['dragleave','drop'].forEach(ev => $('drop').addEventListener(ev, e => { e.preventDefault(); $('drop').classList.remove('hot'); }));
$('drop').addEventListener('drop', e => { const f = e.dataTransfer.files[0]; if(f) readFile(f); });


/* ========== 版本A：牙周病檢查紀錄表 ========== */
const A_ROWS_UP = [
  ['mob','pre','Mobility 術前',1], ['mob','post','Mobility 術後',1],
  ['fur','pre','Furcation 術前',3], ['fur','post','Furcation 術後',3],
  ['pdB','pre','Buccal PD 術前',3], ['pdB','post','Buccal PD 術後',3],
  ['tooth','','Tooth',1],
  ['pdI','pre','Palatal PD 術前',3], ['pdI','post','Palatal PD 術後',3],
  ['note','','Note',1]];
const A_ROWS_LO = [
  ['pdI','pre','Lingual PD 術前',3], ['pdI','post','Lingual PD 術後',3],
  ['tooth','','Tooth',1],
  ['pdB','pre','Buccal PD 術前',3], ['pdB','post','Buccal PD 術後',3],
  ['fur','pre','Furcation 術前',3], ['fur','post','Furcation 術後',3],
  ['mob','pre','Mobility 術前',1], ['mob','post','Mobility 術後',1],
  ['note','','Note',1]];

function emptyA(){ return {pre:{date:'',doctor:''}, post:{date:'',doctor:''},
                          pd:{}, mob:{}, fur:{}, note:{},
                          stats:{auto:true, denom:'deep', total:'', deep:'', improved:'', rate:''}}; }
function pdOf(t){ const k = String(t); const A = S.A;
  if(!A.pd[k]) A.pd[k] = {pre:{B:['','',''],I:['','','']}, post:{B:['','',''],I:['','','']}};
  return A.pd[k]; }
function getA(k){
  const p = k.split('|'), A = S.A;
  if(p[0]==='pd')   return pdOf(p[1])[p[2]][p[3]][+p[4]] || '';
  if(p[0]==='mob')  return (A.mob[p[1]]||{})[p[2]] || '';
  if(p[0]==='fur')  return ((A.fur[p[1]]||{})[p[2]]||{})[p[3]] || '';
  if(p[0]==='note') return A.note[p[1]] || '';
  return '';
}
function setA(k, v){
  const p = k.split('|'), A = S.A;
  if(p[0]==='pd')   pdOf(p[1])[p[2]][p[3]][+p[4]] = v;
  else if(p[0]==='mob'){ (A.mob[p[1]] = A.mob[p[1]] || {pre:'',post:''})[p[2]] = v; }
  else if(p[0]==='fur'){ const f = A.fur[p[1]] = A.fur[p[1]] || {pre:{},post:{}}; (f[p[2]] = f[p[2]]||{})[p[3]] = v; }
  else if(p[0]==='note') A.note[p[1]] = v;
}

function buildA(){
  [['aUpper', UPPER, A_ROWS_UP], ['aLower', LOWER, A_ROWS_LO]].forEach(([id, teeth, rows]) => {
    const g = $(id); g.innerHTML = '';
    rows.forEach(([kind, when, label, per], ri) => {
      g.appendChild(el('div','rl',label));
      teeth.forEach(t => {
        if(kind === 'tooth'){
          const d = el('div','tn', String(t)); d.dataset.tooth = t; g.appendChild(d); return;
        }
        if(per === 1){
          const inp = document.createElement('input');
          inp.className = 'wide'; inp.dataset.t = t;
          inp.dataset.k = kind === 'note' ? `note|${t}` : `mob|${t}|${when}`;
          inp.maxLength = kind === 'note' ? 12 : 3;
          if(kind !== 'note') inp.dataset.adv = '1';
          inp.title = kind === 'note' ? `${t} Note` : `${t} Mobility ${when==='pre'?'術前':'術後'}`;
          g.appendChild(inp); return;
        }
        const side = kind === 'pdB' ? 'B' : 'I';
        SURF(t).forEach((sf, i) => {
          const inp = document.createElement('input');
          inp.dataset.t = t; inp.maxLength = 3;
          if(kind === 'fur'){
            const site = (S.furcation[String(t)] || {})[String(i)];
            inp.dataset.k = `fur|${t}|${when}|${i}`;
            if(!site){ inp.disabled = true; inp.classList.add('na'); }
            else { inp.dataset.adv = '1'; inp.title = `${t} Furcation ${site} ${when==='pre'?'術前':'術後'}`; }
          } else {
            inp.dataset.k = `pd|${t}|${when}|${side}|${i}`; inp.dataset.adv = '1';
            inp.title = `${t} ${side==='B'?'頰側':(teeth===LOWER?'舌側':'腭側')} ${({M:'近心',C:'中央',D:'遠心'})[sf]} PD ${when==='pre'?'術前':'術後'}`;
          }
          g.appendChild(inp);
        });
      });
      if(ri < rows.length - 1 && rows[ri+1][0] !== kind) g.appendChild(el('div','sep'));
    });
  });
}

function renderA(){
  const A = S.A, gone = new Set(S.missing);
  $('aPreDate').value = A.pre.date; $('aPreDoc').value = A.pre.doctor;
  $('aPostDate').value = A.post.date; $('aPostDoc').value = A.post.doctor;
  document.querySelectorAll('#viewA .tn').forEach(d => d.classList.toggle('gone', gone.has(+d.dataset.tooth)));
  document.querySelectorAll('#viewA input[data-k]').forEach(inp => {
    const t = +inp.dataset.t, out = gone.has(t), p = inp.dataset.k.split('|');
    inp.disabled = out || inp.classList.contains('na');
    inp.value = out ? '' : getA(inp.dataset.k);
    inp.classList.remove('deep','imp');
    if(!out && p[0] === 'pd'){
      const pre = num(pdOf(t)['pre'][p[3]][+p[4]]), post = num(pdOf(t)['post'][p[3]][+p[4]]);
      const self = num(inp.value);
      if(self !== null && self >= 5) inp.classList.add('deep');
      if(p[2] === 'post' && pre !== null && post !== null && pre - post >= 2){
        inp.classList.remove('deep'); inp.classList.add('imp');
      }
    }
  });
  statsA();
}
const num = v => { const n = parseFloat(String(v).trim()); return isNaN(n) ? null : n; };

function statsA(){
  const gone = new Set(S.missing), st = S.A.stats;
  let total = 32 - S.missing.length, deep = 0, improved = 0;
  [...UPPER, ...LOWER].filter(t => !gone.has(t)).forEach(t => {
    const pd = pdOf(t); let d = false, im = false;
    ['B','I'].forEach(side => [0,1,2].forEach(i => {
      const a = num(pd.pre[side][i]), b = num(pd.post[side][i]);
      if(a !== null){ if(a >= 5) d = true; if(b !== null && a - b >= 2) im = true; }
    }));
    if(d) deep++; if(im) improved++;
  });
  if(st.auto){ st.total = String(total); st.deep = String(deep); st.improved = String(improved);
    const base = st.denom === 'deep' ? deep : total;
    st.rate = base ? (improved / base * 100).toFixed(1) : '0.0';
  }
  $('stTotal').value = st.total; $('stDeep').value = st.deep;
  $('stImp').value = st.improved; $('stRate').value = st.rate;
  $('stDenom').value = st.denom;
  ['stTotal','stDeep','stImp','stRate'].forEach(id => $(id).disabled = st.auto);
  $('stDenom').disabled = !st.auto;
}

/* 輸入與跳格 */
function advInputs(){ return [...document.querySelectorAll('#viewA input[data-adv]:not(:disabled)')]; }
document.addEventListener('input', e => {
  const inp = e.target;
  if(!inp.dataset || !inp.dataset.k || !inp.closest('#viewA')) return;
  setA(inp.dataset.k, inp.value.trim());
  save(); renderA();
  if(inp.dataset.adv && $('autoAdv').checked && inp.value.trim().length >= 1){
    const list = advInputs(), i = list.indexOf(inp);
    if(i >= 0 && i < list.length - 1) list[i + 1].focus(), list[i + 1].select();
  }
});
document.addEventListener('keydown', e => {
  const inp = e.target;
  if(!inp.dataset || !inp.dataset.k || !inp.closest('#viewA')) return;
  const list = advInputs(), i = list.indexOf(inp);
  const go = j => { if(list[j]){ list[j].focus(); list[j].select(); e.preventDefault(); } };
  if(e.key === 'ArrowRight' || e.key === 'Enter') go(i + 1);
  else if(e.key === 'ArrowLeft') go(i - 1);
  else if(e.key === 'Backspace' && !inp.value && i > 0) go(i - 1);
});
document.addEventListener('focusin', e => { if(e.target.closest && e.target.closest('#viewA') && e.target.tagName === 'INPUT') e.target.select(); });

['aPreDate','aPreDoc','aPostDate','aPostDoc'].forEach(id => {
  const [when, f] = id === 'aPreDate' ? ['pre','date'] : id === 'aPreDoc' ? ['pre','doctor']
                   : id === 'aPostDate' ? ['post','date'] : ['post','doctor'];
  document.addEventListener('input', e => { if(e.target.id === id){ S.A[when][f] = e.target.value; save(); } });
});
$('stAuto').onchange  = e => { S.A.stats.auto = e.target.checked; statsA(); save(); };
$('stDenom').onchange = e => { S.A.stats.denom = e.target.value; statsA(); save(); };
['stTotal','stDeep','stImp','stRate'].forEach(id => {
  const k = {stTotal:'total', stDeep:'deep', stImp:'improved', stRate:'rate'}[id];
  $(id).oninput = e => { S.A.stats[k] = e.target.value; save(); };
});
$('aClear').onclick = () => {
  if(!armedA){ armedA = true; return say('這會清掉版本A 全部的 PD／Mobility／Furcation／Note，確定再按一次。', true); }
  armedA = false; const keep = {pre:S.A.pre, post:S.A.post};
  S.A = emptyA(); S.A.pre = keep.pre; S.A.post = keep.post;
  renderA(); save(); say('版本A 已清空（日期與醫師姓名保留）。');
};
let armedA = false;
$('aFromPlaque').onclick = () => {
  const v1 = S.visits[0], v2 = S.visits[1];
  if(!v1.date && !v2.date) return say('牙菌斑那張還沒填日期。', true);
  if(v1.date)   S.A.pre  = {date:v1.date, doctor:v1.doctor || S.A.pre.doctor};
  if(v2.date)   S.A.post = {date:v2.date, doctor:v2.doctor || S.A.post.doctor};
  renderA(); save(); say('已帶入：術前 ' + (S.A.pre.date||'—') + '、術後 ' + (S.A.post.date||'—') + '，可以再改。');
};

/* 檢視切換 */
document.querySelectorAll('.vbtn').forEach(b => b.onclick = () => {
  S.view = b.dataset.v; save(); showView();
});
function showView(){
  const a = S.view === 'A';
  document.querySelectorAll('.vbtn').forEach(b => b.classList.toggle('on', b.dataset.v === S.view));
  $('viewPlaque').classList.toggle('hide', a);
  $('viewA').classList.toggle('hide', !a);
  $('plaqueBtns').classList.toggle('hide', a);
  $('aBtns').classList.toggle('hide', !a);
  if(a) renderA();
}

/* ---------- 起動（一定要放最後：版本A 的常數要先初始化）---------- */
const prev = load();
if(prev && prev.fileB64){ S = prev; start(); }
