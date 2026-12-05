import * as XLSX from 'xlsx';
import Chart from 'chart.js/auto';
import * as pdfjs from 'pdfjs-dist';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;

const T = {
ar:{title:'FinPlan | تحليل وموازنة وتوقعات',dir:'rtl',dash:'لوحة المعلومات',data:'البيانات',fc:'التوقعات',bud:'الموازنة',var:'الانحرافات',
drop:'اسحب ملف إكسل / CSV / PDF هنا أو اضغط للاختيار',sample:'جرّب بيانات تجريبية',hint:'الصف الأول = أسماء الفترات، والعمود الأول = اسم البند، والباقي أرقام. ملفات PDF يتم استخراج الجداول منها تلقائياً وقد تحتاج مراجعة.',
total:'الإجمالي',avg:'المتوسط',growth:'النمو (أول→آخر)',best:'أعلى فترة',item:'البند',method:'الطريقة',horizon:'عدد الفترات',scen:'السيناريو',
ma:'متوسط متحرك',lin:'اتجاه خطي',seas:'موسمي',base:'أساسي',bestc:'متفائل',worst:'متشائم',pct:'نسبة التغيير %',
incr:'تصاعدي (نمو %)',flat:'ثابت (المتوسط)',zbb:'من الصفر (عدد الفترات الأخيرة)',gen:'إنشاء الموازنة',exp:'تصدير إكسل',nodata:'ارفع ملفاً أولاً من تبويب البيانات.',
budget:'الموازنة',actual:'الفعلي',diff:'الفرق',diffp:'الفرق %',stat:'الحالة',fav:'مُوافق',unf:'غير مُوافق',budfile:'ارفع ملف الموازنة (نفس البنود والفترات)',
periods:'الفترات',lang:'English',rows:'بند',cols:'فترة',forecast:'التوقع',history:'الفعلي',privacy:'بياناتك تبقى في متصفحك ولا تُرفع لأي خادم.',
none:'لا يوجد ملف موازنة بعد. يمكنك استخدام تبويب الموازنة لإنشاء واحدة ثم تصديرها.',useBud:'استخدم الموازنة المُنشأة كمقارنة',hasbud:'تم تحميل موازنة',
cmp:'مقارنة الفترات الأخيرة بالموازنة',lastN:'آخر فترات للمقارنة',sel:'اختر البند'},
en:{title:'FinPlan | Analysis, Budgeting & Forecasting',dir:'ltr',dash:'Dashboard',data:'Data',fc:'Forecast',bud:'Budget',var:'Variance',
drop:'Drop an Excel / CSV / PDF file here or click to choose',sample:'Try sample data',hint:'First row = period names, first column = item names, the rest numbers. PDF tables are extracted automatically and may need review.',
total:'Total',avg:'Average',growth:'Growth (first→last)',best:'Peak period',item:'Item',method:'Method',horizon:'Periods ahead',scen:'Scenario',
ma:'Moving average',lin:'Linear trend',seas:'Seasonal',base:'Base',bestc:'Best',worst:'Worst',pct:'Change %',
incr:'Incremental (growth %)',flat:'Flat (average)',zbb:'Zero-based (last N periods)',gen:'Generate budget',exp:'Export Excel',nodata:'Upload a file first from the Data tab.',
budget:'Budget',actual:'Actual',diff:'Variance',diffp:'Variance %',stat:'Status',fav:'Favorable',unf:'Unfavorable',budfile:'Upload budget file (same items and periods)',
periods:'Periods',lang:'العربية',rows:'items',cols:'periods',forecast:'Forecast',history:'Actual',privacy:'Your data stays in your browser and is never uploaded to a server.',
none:'No budget file yet. Use the Budget tab to generate one and export it.',useBud:'Use generated budget as comparison',hasbud:'Budget loaded',
cmp:'Compare latest periods to budget',lastN:'Latest periods to compare',sel:'Select item'}};
const S={lang:'ar',tab:'data',data:null,budget:null,genBudget:null,item:'__all',charts:[]};
const t=k=>T[S.lang][k];
const fmt=n=>isFinite(n)?Number(n).toLocaleString('en-US',{maximumFractionDigits:0}):'-';
const num=v=>{if(typeof v==='number')return v;if(v==null)return NaN;let s=String(v).trim().replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));let neg=/^\(.*\)$/.test(s)||/-$/.test(s);s=s.replace(/[(),\s٬,SAR﷼%-]/g,m=>m=='-'?'':'' );const n=parseFloat(s);return isNaN(n)?NaN:(neg?-n:n)};
const numRaw=v=>{if(typeof v==='number')return v;if(v==null||v==='')return NaN;let s=String(v).trim();let neg=/^\(.*\)$/.test(s)||/^-/.test(s);s=s.replace(/[^\d.]/g,'');const n=parseFloat(s);return isNaN(n)?NaN:(neg?-n:n)};

function tableFromGrid(grid){
 grid=grid.filter(r=>r&&r.some(c=>c!==''&&c!=null));if(grid.length<2)return null;
 let w=Math.max(...grid.map(r=>r.length));
 // header = first row where most cells are non-numeric text or any, labels in col0
 const header=grid[0].map(String);const periods=[];for(let j=1;j<w;j++)periods.push(header[j]||('P'+j));
 const rows=[];for(const r of grid.slice(1)){const label=String(r[0]??'').trim();const vals=periods.map((_,j)=>numRaw(r[j+1]));
  if(label&&vals.filter(isFinite).length>=Math.max(1,periods.length/2))rows.push({label,vals:vals.map(v=>isFinite(v)?v:0)})}
 return rows.length?{periods,rows}:null}
async function parsePDF(buf){
 const pdf=await pdfjs.getDocument({data:buf}).promise;const lines=[];
 for(let p=1;p<=pdf.numPages;p++){const pg=await pdf.getPage(p);const tc=await pg.getTextContent();const byY={};
  tc.items.forEach(i=>{const y=Math.round(i.transform[5]/3);(byY[y]=byY[y]||[]).push(i)});
  Object.keys(byY).sort((a,b)=>b-a).forEach(y=>{const it=byY[y].sort((a,b)=>a.transform[4]-b.transform[4]);const cells=[];let cur='';let lastEnd=null;
   it.forEach(i=>{const x=i.transform[4];if(lastEnd!=null&&x-lastEnd>8&&cur){cells.push(cur.trim());cur=''}cur+=i.str;lastEnd=x+(i.width||0)});if(cur.trim())cells.push(cur.trim());lines.push(cells)})}
 // merge: label cells then numeric cells
 const grid=lines.map(c=>{const nums=[];let lab=[];c.forEach(x=>{if(isFinite(numRaw(x))&&/\d/.test(x)&&lab.length)nums.push(x);else if(!nums.length)lab.push(x)});return [lab.join(' '),...nums]}).filter(r=>r.length>1);
 if(grid.length<2)return null;
 const n=Math.max(...grid.map(r=>r.length));grid.unshift(['',...Array.from({length:n-1},(_,i)=>'P'+(i+1))]);return tableFromGrid(grid)}
async function readFile(f){
 const buf=await f.arrayBuffer();
 if(/\.pdf$/i.test(f.name))return parsePDF(buf);
 const wb=XLSX.read(buf);const ws=wb.Sheets[wb.SheetNames[0]];return tableFromGrid(XLSX.utils.sheet_to_json(ws,{header:1,defval:''}))}
function sample(){const m=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
 const mk=(b,g,a)=>m.map((_,i)=>Math.round(b*(1+g*i)*(1+a*Math.sin(i/12*6.28))));
 return {periods:m,rows:[{label:'Revenue / الإيرادات',vals:mk(500000,.02,.1)},{label:'COGS / تكلفة المبيعات',vals:mk(300000,.015,.08)},{label:'Salaries / الرواتب',vals:mk(80000,.005,0)},{label:'Rent / الإيجار',vals:mk(25000,0,0)},{label:'Marketing / التسويق',vals:mk(20000,.03,.2)}]}}

// ---- engines
function forecast(vals,method,n){const out=[];const h=[...vals];const L=vals.length;
 if(method==='lin'){const xs=vals.map((_,i)=>i);const mx=(L-1)/2,my=vals.reduce((a,b)=>a+b,0)/L;let sxy=0,sxx=0;xs.forEach((x,i)=>{sxy+=(x-mx)*(vals[i]-my);sxx+=(x-mx)**2});const s=sxx?sxy/sxx:0,i0=my-s*mx;for(let k=0;k<n;k++)out.push(i0+s*(L+k));return out}
 if(method==='seas'){const sp=Math.min(12,L);const avg=vals.reduce((a,b)=>a+b,0)/L;const tr=L>sp?(vals.slice(-sp).reduce((a,b)=>a+b,0)-vals.slice(-2*sp,-sp).reduce((a,b)=>a+b,0))/sp/sp:0;for(let k=0;k<n;k++){const base=vals[L-sp+(k%sp)];out.push(base+tr*(Math.floor(k/sp)+1)*sp)}return out}
 const w=Math.min(3,L);for(let k=0;k<n;k++){const v=h.slice(-w).reduce((a,b)=>a+b,0)/w;h.push(v);out.push(v)}return out}
const scenMul={base:1,best:1.1,worst:.9};
const sumRows=(rows,L)=>Array.from({length:L},(_,j)=>rows.reduce((a,r)=>a+(r.vals[j]||0),0));
function series(item){const d=S.data;if(item==='__all')return sumRows(d.rows,d.periods.length);return d.rows.find(r=>r.label===item).vals}
function destroy(){S.charts.forEach(c=>c.destroy());S.charts=[]}
function chart(id,cfg){const el=document.getElementById(id);if(el)S.charts.push(new Chart(el,cfg))}
function itemSel(id='item'){return `<label>${t('sel')}<select id="${id}"><option value="__all" ${S.item==='__all'?'selected':''}>${t('total')}</option>${S.data.rows.map(r=>`<option ${S.item===r.label?'selected':''}>${r.label}</option>`).join('')}</select></label>`}
function exportXlsx(aoa,name){const ws=XLSX.utils.aoa_to_sheet(aoa);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');XLSX.writeFile(wb,name+'.xlsx')}

// ---- views
const views={
data(){return `<div class="card"><div class="drop" id="drop">${t('drop')}<input type="file" id="file" accept=".xlsx,.xls,.csv,.pdf" hidden></div>
<p class="note">${t('hint')}</p><p class="note">🔒 ${t('privacy')}</p><button class="btn" id="smp">${t('sample')}</button></div>
${S.data?`<div class="card"><b>${S.data.rows.length} ${t('rows')} × ${S.data.periods.length} ${t('cols')}</b><div class="scroll"><table><tr><th>${t('item')}</th>${S.data.periods.map(p=>`<th>${p}</th>`).join('')}</tr>${S.data.rows.map(r=>`<tr><td>${r.label}</td>${r.vals.map(v=>`<td>${fmt(v)}</td>`).join('')}</tr>`).join('')}</table></div></div>`:''}`},
dash(){if(!S.data)return `<div class="card">${t('nodata')}</div>`;const v=series(S.item),L=v.length,tot=v.reduce((a,b)=>a+b,0),g=v[0]?(v[L-1]-v[0])/Math.abs(v[0])*100:0,mi=v.indexOf(Math.max(...v));
 return `<div class="row">${itemSel()}</div><div class="kpis"><div class="kpi">${t('total')}<b>${fmt(tot)}</b></div><div class="kpi">${t('avg')}<b>${fmt(tot/L)}</b></div><div class="kpi ${g>=0?'pos':'neg'}">${t('growth')}<b>${g.toFixed(1)}%</b></div><div class="kpi">${t('best')}<b>${S.data.periods[mi]}</b></div></div>
<div class="card"><canvas id="c1"></canvas></div><div class="card"><canvas id="c2"></canvas></div>`},
fc(){if(!S.data)return `<div class="card">${t('nodata')}</div>`;const s=S.fs||(S.fs={method:'ma',n:6,scen:'base'});
 return `<div class="row">${itemSel()}<label>${t('method')}<select id="fm">${['ma','lin','seas'].map(k=>`<option value="${k}" ${s.method===k?'selected':''}>${t(k)}</option>`).join('')}</select></label>
<label>${t('horizon')}<input id="fn" type="number" min="1" max="36" value="${s.n}"></label><label>${t('scen')}<select id="fs">${[['base','base'],['best','bestc'],['worst','worst']].map(([k,l])=>`<option value="${k}" ${s.scen===k?'selected':''}>${t(l)}</option>`).join('')}</select></label><button class="btn pri" id="fx">${t('exp')}</button></div>
<div class="card"><canvas id="c1"></canvas></div><div class="card scroll" id="ft"></div>`},
bud(){if(!S.data)return `<div class="card">${t('nodata')}</div>`;const s=S.bs||(S.bs={method:'incr',g:5,n:3,h:12});
 return `<div class="row"><label>${t('method')}<select id="bm">${['incr','flat','zbb'].map(k=>`<option value="${k}" ${s.method===k?'selected':''}>${t(k)}</option>`).join('')}</select></label>
<label>${t('pct')}<input id="bg" type="number" value="${s.g}"></label><label>${t('lastN')}<input id="bn" type="number" min="1" value="${s.n}"></label><label>${t('horizon')}<input id="bh" type="number" min="1" max="36" value="${s.h}"></label>
<button class="btn pri" id="bgen">${t('gen')}</button><button class="btn" id="bx">${t('exp')}</button></div><div class="card scroll" id="bt">${S.genBudget?budTable():''}</div>`},
var(){if(!S.data)return `<div class="card">${t('nodata')}</div>`;
 return `<div class="row"><label>${t('budfile')}<input type="file" id="bfile" accept=".xlsx,.xls,.csv,.pdf"></label>${S.genBudget?`<button class="btn" id="usegen">${t('useBud')}</button>`:''}</div><div id="vt">${S.budget?varTable():`<div class="card note">${t('none')}</div>`}</div>`}};
function budTable(){const b=S.genBudget;const tot=sumRows(b.rows,b.periods.length);return `<table><tr><th>${t('item')}</th>${b.periods.map(p=>`<th>${p}</th>`).join('')}<th>${t('total')}</th></tr>${b.rows.map(r=>`<tr><td>${r.label}</td>${r.vals.map(v=>`<td>${fmt(v)}</td>`).join('')}<td><b>${fmt(r.vals.reduce((a,c)=>a+c,0))}</b></td></tr>`).join('')}<tr><th>${t('total')}</th>${tot.map(v=>`<th>${fmt(v)}</th>`).join('')}<th>${fmt(tot.reduce((a,c)=>a+c,0))}</th></tr></table>`}
function genBudget(){const s=S.bs,d=S.data;const rows=d.rows.map(r=>{let vals;const L=r.vals.length;
 if(s.method==='incr'){const last=r.vals.slice(-Math.min(12,L));vals=Array.from({length:s.h},(_,k)=>last[k%last.length]*(1+s.g/100))}
 else{const n=s.method==='flat'?L:Math.min(s.n,L);const a=r.vals.slice(-n).reduce((x,y)=>x+y,0)/n;vals=Array.from({length:s.h},()=>a*(s.method==='flat'?1+s.g/100:1))}
 return {label:r.label,vals:vals.map(Math.round)}});
 S.genBudget={periods:Array.from({length:s.h},(_,i)=>'B'+(i+1)),rows}}
function varTable(){const d=S.data,b=S.budget;const L=Math.min(d.periods.length,b.periods.length);
 const rows=d.rows.map(r=>{const br=b.rows.find(x=>x.label===r.label);if(!br)return null;const a=r.vals.slice(0,L).reduce((x,y)=>x+y,0),bu=br.vals.slice(0,L).reduce((x,y)=>x+y,0);
  const isCost=/cost|cogs|expense|salar|rent|market|تكلف|مصروف|رواتب|إيجار|تسويق/i.test(r.label);const diff=a-bu;const fav=isCost?diff<=0:diff>=0;return {l:r.label,a,bu,diff,p:bu?diff/Math.abs(bu)*100:0,fav}}).filter(Boolean);
 if(!rows.length)return `<div class="card note">${t('none')}</div>`;
 return `<div class="card"><canvas id="c1"></canvas></div><div class="card scroll"><table><tr><th>${t('item')}</th><th>${t('actual')}</th><th>${t('budget')}</th><th>${t('diff')}</th><th>${t('diffp')}</th><th>${t('stat')}</th></tr>${rows.map(r=>`<tr><td>${r.l}</td><td>${fmt(r.a)}</td><td>${fmt(r.bu)}</td><td>${fmt(r.diff)}</td><td>${r.p.toFixed(1)}%</td><td class="${r.fav?'fav':'unf'}">${r.fav?t('fav'):t('unf')}</td></tr>`).join('')}</table></div>`}
function varChart(){const d=S.data,b=S.budget;if(!b)return;const L=Math.min(d.periods.length,b.periods.length);const rows=d.rows.filter(r=>b.rows.find(x=>x.label===r.label));
 chart('c1',{type:'bar',data:{labels:rows.map(r=>r.label),datasets:[{label:t('actual'),data:rows.map(r=>r.vals.slice(0,L).reduce((a,c)=>a+c,0)),backgroundColor:'#0f5c4d'},{label:t('budget'),data:rows.map(r=>b.rows.find(x=>x.label===r.label).vals.slice(0,L).reduce((a,c)=>a+c,0)),backgroundColor:'#e0a526'}]}})}

function fcData(){const s=S.fs,v=series(S.item);const f=forecast(v,s.method,s.n).map(x=>x*scenMul[s.scen]);return {v,f}}
function wire(){
 const $=id=>document.getElementById(id);
 const load=async f=>{try{const d=await readFile(f);if(!d){alert(S.lang==='ar'?'ما قدرت أقرأ جداول من الملف':'Could not read a table from this file');return null}return d}catch(e){alert(e.message);return null}};
 if(S.tab==='data'){$('drop').onclick=()=>$('file').click();$('file').onchange=async e=>{const d=await load(e.target.files[0]);if(d){S.data=d;S.item='__all';render()}};
  $('drop').ondragover=e=>e.preventDefault();$('drop').ondrop=async e=>{e.preventDefault();const d=await load(e.dataTransfer.files[0]);if(d){S.data=d;render()}};$('smp').onclick=()=>{S.data=sample();render()}}
 if(S.data&&$('item'))$('item').onchange=e=>{S.item=e.target.value;render()};
 if(S.tab==='dash'&&S.data){const v=series(S.item),p=S.data.periods;chart('c1',{type:'line',data:{labels:p,datasets:[{label:S.item==='__all'?t('total'):S.item,data:v,borderColor:'#0f5c4d',tension:.3}]}});
  chart('c2',{type:'bar',data:{labels:S.data.rows.map(r=>r.label),datasets:[{label:t('total'),data:S.data.rows.map(r=>r.vals.reduce((a,c)=>a+c,0)),backgroundColor:'#0f5c4d'}]}})}
 if(S.tab==='fc'&&S.data){const upd=()=>{const s=S.fs;s.method=$('fm').value;s.n=Math.max(1,+$('fn').value||6);s.scen=$('fs').value;const {v,f}=fcData(),p=S.data.periods;
   destroy();const lab=[...p,...f.map((_,i)=>'F'+(i+1))];chart('c1',{type:'line',data:{labels:lab,datasets:[{label:t('history'),data:[...v,...f.map(()=>null)],borderColor:'#0f5c4d'},{label:t('forecast'),data:[...v.map((_,i)=>i==v.length-1?v[i]:null),...f],borderColor:'#e0a526',borderDash:[6,4]}]}});
   $('ft').innerHTML=`<table><tr><th></th>${f.map((_,i)=>`<th>F${i+1}</th>`).join('')}<th>${t('total')}</th></tr><tr><td>${t('forecast')}</td>${f.map(x=>`<td>${fmt(x)}</td>`).join('')}<td><b>${fmt(f.reduce((a,c)=>a+c,0))}</b></td></tr></table>`};
  ['fm','fn','fs'].forEach(i=>$(i).onchange=upd);upd();$('fx').onclick=()=>{const {v,f}=fcData();exportXlsx([['',...S.data.periods,...f.map((_,i)=>'F'+(i+1))],[S.item,...v,...f.map(x=>Math.round(x))]],'forecast')}}
 if(S.tab==='bud'&&S.data){const rd=()=>{const s=S.bs;s.method=$('bm').value;s.g=+$('bg').value||0;s.n=+$('bn').value||3;s.h=Math.max(1,+$('bh').value||12)};
  $('bgen').onclick=()=>{rd();genBudget();$('bt').innerHTML=budTable()};
  $('bx').onclick=()=>{if(!S.genBudget){rd();genBudget()}const b=S.genBudget;exportXlsx([[t('item'),...b.periods],...b.rows.map(r=>[r.label,...r.vals])],'budget')}}
 if(S.tab==='var'&&S.data){$('bfile').onchange=async e=>{const d=await load(e.target.files[0]);if(d){S.budget=d;render()}};if($('usegen'))$('usegen').onclick=()=>{S.budget=S.genBudget;render()};varChart()}
}
function render(){destroy();const L=S.lang;document.documentElement.dir=T[L].dir;document.documentElement.lang=L;document.title=t('title');
 document.getElementById('app').innerHTML=`<header><h1>FinPlan</h1><button class="btn" id="lg">${t('lang')}</button></header><nav>${['data','dash','fc','bud','var'].map(k=>`<button class="${S.tab===k?'on':''}" data-t="${k}">${t(k)}</button>`).join('')}</nav><main>${views[S.tab]()}</main>`;
 document.getElementById('lg').onclick=()=>{S.lang=S.lang==='ar'?'en':'ar';render()};document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>{S.tab=b.dataset.t;render()});wire()}
render();
