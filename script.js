const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const norm=v=>String(v??'').replace(/^\s*SR\s*:\s*/i,'').trim().toUpperCase();
const FIELDS=[
 ['aSerial','Ageing: serial no.',/serial|imei/i,'A',1],
 ['aModel','Ageing: model',/model|item name|description|product/i,'A',1],
 ['aBranch','Ageing: branch',/branch|store|location/i,'A',1],
 ['aAge','Ageing: days or bucket (optional)',/age|days|bucket/i,'A',0],
 ['sSerial','Sales: serial no.',/serial|imei/i,'S',1],
 ['sDate','Sales: date',/date/i,'S',1],
 ['sBranch','Sales: branch',/branch|store|location/i,'S',1],
 ['sQty','Sales: qty (negative = return)',/qty|quantity/i,'S',0],
 ['sSlp','Sales: SLP name',/slp|sales ?person|salesman|executive/i,'S',0],
 ['aValue','Ageing: stock value',/value|amount|stock ?val/i,'A',0],
 ['aCat','Ageing: category (optional)',/categor|class/i,'A',0],
 ['sBasic','Sales: basic value',/basic/i,'S',0],
 ['sCost','Sales: item cost',/item ?cost|cost/i,'S',0],
 ['sCat','Sales: category (used if Ageing has none)',/categor|class/i,'S',0],
 ['aDesc','Ageing: product description',/desc/i,'A',0],
 ['aGroup','Ageing: group / class name (optional)',/class|group/i,'A',0],
 ['sDesc','Sales: product description (used if Ageing has none)',/desc/i,'S',0],
 ['sClass','Sales: class name (= Group name)',/class/i,'S',0]
];
let AG=[],SL=[],ROWS=[],VIEW=[],TBL=[],page=0,charts={};
const PS=100, BASE=['Group Name','Product Description','Sellout Date','Sellout Branch','Basic Value','Item Cost','Qty','SLP Name'];
const toNum=v=>{const n=Number(String(v??'').replace(/,/g,''));return isNaN(n)?0:n};

function readAll(file,cb){
  const r=new FileReader();
  r.onload=e=>{
    const wb=XLSX.read(e.target.result,{type:'array',cellDates:true});
    let out=[];wb.SheetNames.forEach(n=>{out=out.concat(XLSX.utils.sheet_to_json(wb.Sheets[n],{defval:''}))});
    cb(out);
  };
  r.readAsArrayBuffer(file);
}
function headers(rows){const h=new Set();rows.slice(0,50).forEach(r=>Object.keys(r).forEach(k=>h.add(k)));return [...h];}
function tryMap(){
  if(!AG.length||!SL.length)return;
  const hA=headers(AG),hS=headers(SL),box=$('map');
  box.innerHTML=FIELDS.map(f=>{
    const h=f[3]==='A'?hA:hS, guess=h.find(x=>f[2].test(x))||'';
    return `<div><label for="m_${f[0]}">${f[1]}</label><select id="m_${f[0]}">${f[4]?'':'<option value="">(none)</option>'}${h.map(x=>`<option ${x===guess?'selected':''}>${esc(x)}</option>`).join('')}</select></div>`;
  }).join('');
  FIELDS.forEach(f=>{if(!f[4]&&!(f[3]==='A'?hA:hS).some(x=>f[2].test(x)))$('m_'+f[0]).value=''});
  box.classList.remove('hide');$('go').classList.remove('hide');
  $('msg').textContent='Check the column matches above, then build.';
}
$('fa').onchange=e=>e.target.files[0]&&readAll(e.target.files[0],r=>{AG=r;tryMap()});
$('fs').onchange=e=>e.target.files[0]&&readAll(e.target.files[0],r=>{SL=r;tryMap()});

const fmt=d=>d instanceof Date?`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`:String(d??'');
function bucket(v){
  if(v===''||v==null)return 'n/a';
  const n=Number(v);if(isNaN(n))return String(v);
  return n<=30?'0-30':n<=60?'31-60':n<=90?'61-90':n<=180?'91-180':'180+';
}
$('go').onclick=()=>{
  const m={};FIELDS.forEach(f=>m[f[0]]=$('m_'+f[0]).value);
  const sale=new Map();
  SL.forEach(r=>{
    const k=norm(r[m.sSerial]);if(!k)return;
    let q=m.sQty?Number(r[m.sQty]):1;if(isNaN(q))q=1;
    let o=sale.get(k);if(!o){o={q:0,d:'',b:'',s:'',v:0,c:0,cat:'',desc:'',cls:''};sale.set(k,o)}
    o.q+=q;o.v+=m.sBasic?toNum(r[m.sBasic]):0;o.c+=m.sCost?toNum(r[m.sCost]):0;
    if(q>0){o.d=r[m.sDate];o.b=r[m.sBranch];o.s=m.sSlp?r[m.sSlp]:'';o.cat=m.sCat?r[m.sCat]:'';o.desc=m.sDesc?r[m.sDesc]:'';o.cls=m.sClass?r[m.sClass]:''}
  });
  ROWS=AG.map(r=>{
    const o=sale.get(norm(r[m.aSerial])),sold=o&&o.q>0?1:0;
    const cat=m.aCat?r[m.aCat]:(sold?o.cat:'');
    const desc=String((m.aDesc?r[m.aDesc]:(sold?o.desc:''))||'n/a'),grp=String((m.aGroup?r[m.aGroup]:(sold?o.cls:''))||'n/a');
    return {...r,'Group Name':grp,'Product Description':desc,'Sellout Date':sold?fmt(o.d):'','Sellout Branch':sold?o.b:'','Basic Value':sold?o.v:'','Item Cost':sold?o.c:'','Qty':sold,'SLP Name':sold?o.s:'',
      _model:String(r[m.aModel]||'n/a'),_branch:String(r[m.aBranch]||'n/a'),_bucket:m.aAge?bucket(r[m.aAge]):'n/a',
      _cat:String(cat||'n/a'),_desc:desc,_group:grp,_aval:m.aValue?toNum(r[m.aValue]):0,_sval:sold?o.v:0,_cost:sold?o.c:0};
  });
  TBL=Object.keys(AG[0]||{}).filter(k=>!BASE.includes(k)).concat(BASE);
  const fill=(id,key)=>{const u=[...new Set(ROWS.map(r=>r[key]))].sort();$(id).innerHTML='<option value="">All</option>'+u.map(x=>`<option>${esc(x)}</option>`).join('')};
  fill('fBranch','_branch');fill('fModel','_model');fill('fBucket','_bucket');fill('fDesc','_desc');fill('fGroup','_group');
  $('load').classList.add('hide');$('dash').classList.remove('hide');
  apply();
};
function apply(){
  const b=$('fBranch').value,mo=$('fModel').value,bu=$('fBucket').value,st=$('fStatus').value,de=$('fDesc').value,gr=$('fGroup').value;
  VIEW=ROWS.filter(r=>(!b||r._branch===b)&&(!mo||r._model===mo)&&(!bu||r._bucket===bu)&&(!de||r._desc===de)&&(!gr||r._group===gr)&&(!st||String(r.Qty)===st));
  page=0;render();
}
['fBranch','fModel','fDesc','fGroup','fBucket','fStatus'].forEach(i=>$(i).onchange=apply);
$('reset').onclick=()=>{['fBranch','fModel','fDesc','fGroup','fBucket','fStatus'].forEach(i=>$(i).value='');apply()};
$('q').oninput=()=>{page=0;renderTable()};
$('pv').onclick=()=>{if(page>0){page--;renderTable()}};
$('nx').onclick=()=>{page++;renderTable()};
document.querySelectorAll('.tabs button').forEach(b=>b.onclick=()=>{
  document.querySelectorAll('.tabs button').forEach(x=>x.classList.toggle('on',x===b));
  cur=b.dataset.t;['t1','t2','t3','t4','t5'].forEach(t=>$(t).classList.toggle('hide',t!==cur));renderTab();
});
$('dim').onchange=renderCharts;
$('dl').onclick=()=>{
  const out=VIEW.map(r=>{const o={};TBL.forEach(k=>o[k]=r[k]);return o});
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(out),'Ageing Sellout');
  XLSX.writeFile(wb,'Ageing_Sellout_Filtered.xlsx');
};

function render(){
  const a=VIEW.length,s=VIEW.reduce((t,r)=>t+r.Qty,0),p=a?s/a*100:0;
  $('kA').textContent=a.toLocaleString();$('kS').textContent=s.toLocaleString();
  $('kU').textContent=(a-s).toLocaleString();$('kP').textContent=p.toFixed(1)+'%';
  const T=tot(by('_branch'));
  $('kV').textContent=N(T.av);$('kSV').textContent=N(T.sv);$('kG').textContent=pc(T.sv-T.c,T.c);
  $('barFill').style.width=p+'%';$('barFill').textContent=s?`${p.toFixed(1)}% sold`:'';
  renderTable();
  renderTab();
}
function renderTable(){
  const q=$('q').value.trim().toLowerCase();
  const rows=q?VIEW.filter(r=>TBL.some(k=>String(r[k]).toLowerCase().includes(q))):VIEW;
  const pages=Math.max(1,Math.ceil(rows.length/PS));if(page>=pages)page=pages-1;
  const sl=rows.slice(page*PS,page*PS+PS);
  $('tbl').innerHTML='<thead><tr>'+TBL.map(k=>`<th>${esc(k)}</th>`).join('')+'</tr></thead><tbody>'+
    sl.map(r=>`<tr class="${r.Qty?'s':''}">`+TBL.map(k=>`<td>${esc(r[k] instanceof Date?fmt(r[k]):r[k])}</td>`).join('')+'</tr>').join('')+'</tbody>';
  $('cnt').textContent=`${rows.length.toLocaleString()} rows`;
  $('pn').textContent=`Page ${page+1} of ${pages}`;
}
function group(key){
  const g=new Map();
  VIEW.forEach(r=>{const o=g.get(r[key])||{t:0,s:0};o.t++;o.s+=r.Qty;g.set(r[key],o)});
  return [...g].map(([k,v])=>({k,...v})).sort((x,y)=>y.t-x.t);
}
function renderCharts(){
  const key=$('dim').value,g=group(key),top=g.slice(0,15);
  Chart.defaults.color='#14213D';
  mk('c1',{type:'bar',
    data:{labels:top.map(x=>x.k),datasets:[
      {label:'Sold',data:top.map(x=>x.s),backgroundColor:'#0F766E'},
      {label:'Not sold',data:top.map(x=>x.t-x.s),backgroundColor:'#D9A441'}]},
    options:{indexAxis:'y',maintainAspectRatio:false,scales:{x:{stacked:true},y:{stacked:true}}}});
  const d=new Map();VIEW.forEach(r=>{if(r.Qty&&r['Sellout Date'])d.set(r['Sellout Date'],(d.get(r['Sellout Date'])||0)+1)});
  const ds=[...d].sort((x,y)=>x[0]<y[0]?-1:1);
  mk('c2',{type:'line',
    data:{labels:ds.map(x=>x[0]),datasets:[{label:'Units sold',data:ds.map(x=>x[1]),borderColor:'#0F766E',backgroundColor:'#0F766E33',fill:true,tension:.25,pointRadius:2}]},
    options:{maintainAspectRatio:false}});
  $('pvt').innerHTML='<thead><tr><th>'+esc($('dim').selectedOptions[0].text)+'</th><th class="n">Ageing</th><th class="n">Sold</th><th class="n">Not sold</th><th>Sellout %</th></tr></thead><tbody>'+
    g.slice(0,300).map(x=>{const p=x.s/x.t*100;return `<tr><td>${esc(x.k)}</td><td class="n">${x.t}</td><td class="n">${x.s}</td><td class="n">${x.t-x.s}</td><td><span class="pb" style="width:${p*.8}px"></span>${p.toFixed(1)}%</td></tr>`}).join('')+'</tbody>';
}

let cur='t1';
const N=n=>Math.round(n).toLocaleString('en-IN');
const pc=(a,b)=>b?(a/b*100).toFixed(1)+'%':'-';
function mk(id,cfg){if(charts[id])charts[id].destroy();Chart.defaults.color='#14213D';charts[id]=new Chart($(id),cfg)}
function renderTab(){if(cur==='t2')renderCharts();else if(cur==='t3')renderStore();else if(cur==='t4')renderShare();else if(cur==='t5')renderGP()}
function by(key){
  const g=new Map();
  VIEW.forEach(r=>{const o=g.get(r[key])||{k:r[key],t:0,av:0,s:0,sv:0,c:0};o.t++;o.av+=r._aval;if(r.Qty){o.s++;o.sv+=r._sval;o.c+=r._cost}g.set(r[key],o)});
  return [...g.values()].sort((x,y)=>y.av-x.av||y.t-x.t);
}
const tot=a=>a.reduce((t,x)=>({t:t.t+x.t,av:t.av+x.av,s:t.s+x.s,sv:t.sv+x.sv,c:t.c+x.c}),{t:0,av:0,s:0,sv:0,c:0});
function mkTable(id,head,rows,foot){
  $(id).innerHTML='<thead><tr>'+head.map((h,i)=>`<th class="${i?'n':''}">${esc(h)}</th>`).join('')+'</tr></thead><tbody>'+
    rows.map(r=>'<tr>'+r.map((c,i)=>`<td class="${i?'n':''}">${c}</td>`).join('')+'</tr>').join('')+'</tbody>'+
    (foot?'<tfoot><tr>'+foot.map((c,i)=>`<td class="${i?'n':''}">${c}</td>`).join('')+'</tr></tfoot>':'');
}
function renderStore(){
  const g=by('_branch'),T=tot(g);
  mkTable('stt',['Store','Ageing qty','Ageing value','Sellout qty','Sellout value','Balance qty','Sellout %'],
    g.map(x=>[esc(x.k),N(x.t),N(x.av),N(x.s),N(x.sv),N(x.t-x.s),pc(x.s,x.t)]),
    ['<b>Total</b>',N(T.t),N(T.av),N(T.s),N(T.sv),N(T.t-T.s),pc(T.s,T.t)].map((c,i)=>i?`<b>${c}</b>`:c));
}
function donut(id,g,f){
  const s=[...g].sort((a,b)=>f(b)-f(a)),top=s.slice(0,12),rest=s.slice(12).reduce((t,x)=>t+f(x),0);
  const lab=top.map(x=>x.k),dat=top.map(f);if(rest>0){lab.push('Others');dat.push(rest)}
  mk(id,{type:'doughnut',data:{labels:lab,datasets:[{data:dat,backgroundColor:lab.map((_,i)=>`hsl(${(i*47+170)%360},55%,${40+(i%3)*10}%)`)}]},options:{maintainAspectRatio:false,plugins:{legend:{position:'right'}}}});
}
function renderShare(){
  const g=by('_branch'),T=tot(g);
  donut('c3',g,x=>x.t);donut('c4',g,x=>x.av);
  const bar=p=>`<span class="pb" style="width:${p*1.2}px"></span>${p.toFixed(1)}%`;
  mkTable('sht',['Branch','Ageing qty','Qty share','Ageing value','Value share'],
    g.map(x=>[esc(x.k),N(x.t),bar(T.t?x.t/T.t*100:0),N(x.av),bar(T.av?x.av/T.av*100:0)]),
    ['<b>Total</b>',`<b>${N(T.t)}</b>`,'<b>100%</b>',`<b>${N(T.av)}</b>`,'<b>100%</b>']);
}
function renderGP(){
  const g=by('_cat').filter(x=>x.s>0).sort((a,b)=>b.sv-a.sv),T=tot(g);
  mk('c5',{type:'bar',data:{labels:g.map(x=>x.k),datasets:[{label:'GP %',data:g.map(x=>x.c?+((x.sv-x.c)/x.c*100).toFixed(2):0),backgroundColor:'#0F766E'}]},options:{maintainAspectRatio:false}});
  mkTable('gpt',['Category','Sold qty','Basic value','Item cost','GP','GP %'],
    g.map(x=>[esc(x.k),N(x.s),N(x.sv),N(x.c),N(x.sv-x.c),pc(x.sv-x.c,x.c)]),
    ['<b>Total</b>',N(T.s),N(T.sv),N(T.c),N(T.sv-T.c),pc(T.sv-T.c,T.c)].map((c,i)=>i?`<b>${c}</b>`:c));
}
