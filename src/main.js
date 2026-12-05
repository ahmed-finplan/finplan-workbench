import * as XLSX from 'xlsx';
import Chart from 'chart.js/auto';
import * as pdfjs from 'pdfjs-dist';
import {jsPDF} from 'jspdf';
import html2canvas from 'html2canvas';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;

const T = {
ar:{title:'النخبة بلان | تحليل وموازنة وتوقعات',dir:'rtl',dash:'لوحة المعلومات',data:'البيانات',fc:'التوقعات',bud:'الموازنة',var:'الانحرافات',
drop:'اسحب ملف إكسل / CSV / PDF هنا أو اضغط للاختيار',sample:'جرّب بيانات تجريبية',hint:'الصف الأول = أسماء الفترات، والعمود الأول = اسم البند، والباقي أرقام. ملفات PDF يتم استخراج الجداول منها تلقائياً وقد تحتاج مراجعة.',
total:'الإجمالي',avg:'المتوسط',growth:'النمو (أول→آخر)',best:'أعلى فترة',item:'البند',method:'الطريقة',horizon:'عدد الفترات',scen:'السيناريو',
ma:'متوسط متحرك',lin:'اتجاه خطي',seas:'موسمي',base:'أساسي',bestc:'متفائل',worst:'متشائم',pct:'نسبة التغيير %',
incr:'تصاعدي (نمو %)',flat:'ثابت (المتوسط)',zbb:'من الصفر (عدد الفترات الأخيرة)',gen:'إنشاء الموازنة',exp:'تصدير إكسل',nodata:'ارفع ملفاً أولاً من تبويب البيانات.',
budget:'الموازنة',actual:'الفعلي',diff:'الفرق',diffp:'الفرق %',stat:'الحالة',fav:'مُوافق',unf:'غير مُوافق',budfile:'ارفع ملف الموازنة (نفس البنود والفترات)',
periods:'الفترات',lang:'English',rows:'بند',cols:'فترة',forecast:'التوقع',history:'الفعلي',privacy:'بياناتك تبقى في متصفحك ولا تُرفع لأي خادم.',
none:'لا يوجد ملف موازنة بعد. يمكنك استخدام تبويب الموازنة لإنشاء واحدة ثم تصديرها.',useBud:'استخدم الموازنة المُنشأة كمقارنة',hasbud:'تم تحميل موازنة',
cmp:'مقارنة الفترات الأخيرة بالموازنة',lastN:'آخر فترات للمقارنة',sel:'اختر البند',
tb:'ميزان المراجعة',bs:'القوائم والنسب',pdf:'تحميل PDF',xall:'تصدير مصنف التحليل',xf:'إكسل بمعادلات حية',account:'الحساب',debit:'مدين',credit:'دائن',acctype:'التصنيف',
balanced:'الميزان متوازن',notbal:'الميزان غير متوازن',tbhint:'ارفع ميزان مراجعة بسيط أو ملف المحاسبة الكامل (شجرة حسابات + قيود يومية + ميزان): الأداة تقرأ الشيتات، تفرّق الحسابات الرئيسية عن الفرعية، تفحص الشجرة وتصحّحها، وتبني القوائم والتدفقات النقدية. التصنيف يُخمّن تلقائياً ويمكنك تعديله.',
tbfile:'ارفع ميزان المراجعة',tbsample:'ميزان تجريبي',ca:'أصول متداولة',nca:'أصول ثابتة',cl:'خصوم متداولة',ncl:'خصوم طويلة الأجل',eq:'حقوق الملكية',rev:'إيرادات',cogs:'تكلفة المبيعات',opx:'مصروفات',
assets:'إجمالي الأصول',liabs:'إجمالي الخصوم',equity:'حقوق الملكية',ni:'صافي الربح',gp:'مجمل الربح',wc:'رأس المال العامل',cr:'نسبة التداول',qr:'النسبة السريعة',de:'الخصوم إلى الملكية',er:'نسبة الملكية',gm:'هامش مجمل الربح',nm:'هامش صافي الربح',roa:'العائد على الأصول',roe:'العائد على الملكية',
is:'قائمة الدخل',bsheet:'المركز المالي',notb:'ارفع ميزان المراجعة من تبويب ميزان المراجعة أولاً.',check:'فحص: الأصول = الخصوم + الملكية + الربح',
topitems:'أعلى البنود',share:'حصة كل بند',stack:'البنود حسب الفترة',pdfwait:'جارٍ إنشاء PDF...',libs:'مكتبات مجانية: Chart.js وSheetJS وpdf.js وjsPDF وhtml2canvas'},
en:{title:'Elite Plan | Analysis, Budgeting & Forecasting',dir:'ltr',dash:'Dashboard',data:'Data',fc:'Forecast',bud:'Budget',var:'Variance',
drop:'Drop an Excel / CSV / PDF file here or click to choose',sample:'Try sample data',hint:'First row = period names, first column = item names, the rest numbers. PDF tables are extracted automatically and may need review.',
total:'Total',avg:'Average',growth:'Growth (first→last)',best:'Peak period',item:'Item',method:'Method',horizon:'Periods ahead',scen:'Scenario',
ma:'Moving average',lin:'Linear trend',seas:'Seasonal',base:'Base',bestc:'Best',worst:'Worst',pct:'Change %',
incr:'Incremental (growth %)',flat:'Flat (average)',zbb:'Zero-based (last N periods)',gen:'Generate budget',exp:'Export Excel',nodata:'Upload a file first from the Data tab.',
budget:'Budget',actual:'Actual',diff:'Variance',diffp:'Variance %',stat:'Status',fav:'Favorable',unf:'Unfavorable',budfile:'Upload budget file (same items and periods)',
periods:'Periods',lang:'العربية',rows:'items',cols:'periods',forecast:'Forecast',history:'Actual',privacy:'Your data stays in your browser and is never uploaded to a server.',
none:'No budget file yet. Use the Budget tab to generate one and export it.',useBud:'Use generated budget as comparison',hasbud:'Budget loaded',
cmp:'Compare latest periods to budget',lastN:'Latest periods to compare',sel:'Select item',
tb:'Trial balance',bs:'Statements & ratios',pdf:'Download PDF',xall:'Export analysis workbook',xf:'Excel with live formulas',account:'Account',debit:'Debit',credit:'Credit',acctype:'Class',
balanced:'Trial balance is balanced',notbal:'Trial balance is NOT balanced',tbhint:'Upload a simple trial balance or a full accounting workbook (chart of accounts + journal + trial balance): the tool reads the sheets, tells main from sub accounts, checks and fixes the chart, and builds the statements and cash flow. Classes are guessed and can be changed.',
tbfile:'Upload trial balance',tbsample:'Sample trial balance',ca:'Current assets',nca:'Fixed assets',cl:'Current liabilities',ncl:'Long-term liabilities',eq:'Equity',rev:'Revenue',cogs:'Cost of sales',opx:'Expenses',
assets:'Total assets',liabs:'Total liabilities',equity:'Equity',ni:'Net income',gp:'Gross profit',wc:'Working capital',cr:'Current ratio',qr:'Quick ratio',de:'Debt to equity',er:'Equity ratio',gm:'Gross margin',nm:'Net margin',roa:'Return on assets',roe:'Return on equity',
is:'Income statement',bsheet:'Balance sheet',notb:'Upload a trial balance in the Trial balance tab first.',check:'Check: Assets = Liabilities + Equity + Net income',
topitems:'Top items',share:'Share by item',stack:'Items by period',pdfwait:'Building PDF...',libs:'Free libraries: Chart.js, SheetJS, pdf.js, jsPDF, html2canvas'}};
const S={lang:'ar',tab:'data',data:null,budget:null,genBudget:null,item:'__all',charts:[]};
const t=k=>T[S.lang][k];
const fmt=n=>isFinite(n)?Number(n).toLocaleString('en-US',{maximumFractionDigits:0}):'-';
const num=v=>{if(typeof v==='number')return v;if(v==null)return NaN;let s=String(v).trim().replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));let neg=/^\(.*\)$/.test(s)||/-$/.test(s);s=s.replace(/[(),\s٬,SAR﷼%-]/g,m=>m=='-'?'':'' );const n=parseFloat(s);return isNaN(n)?NaN:(neg?-n:n)};
const numRaw=v=>{if(typeof v==='number')return v;if(v==null||v==='')return NaN;let s=String(v).trim().replace(/[\u0660-\u0669]/g,d=>d.charCodeAt(0)-1632).replace(/[\u06F0-\u06F9]/g,d=>d.charCodeAt(0)-1776).replace(/\u066B/g,'.').replace(/\u066C/g,'');let neg=/^\(.*\)$/.test(s)||/^-/.test(s);s=s.replace(/[^\d.]/g,'');const n=parseFloat(s);return isNaN(n)?NaN:(neg?-n:n)};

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
<div class="card"><canvas id="c1"></canvas></div><div class="card"><canvas id="c2"></canvas></div><div class="card"><canvas id="c3"></canvas></div><div class="card"><canvas id="c4"></canvas></div>`},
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
 chart('c1',{type:'bar',data:{labels:rows.map(r=>r.label),datasets:[{label:t('actual'),data:rows.map(r=>r.vals.slice(0,L).reduce((a,c)=>a+c,0)),backgroundColor:'#14285a'},{label:t('budget'),data:rows.map(r=>b.rows.find(x=>x.label===r.label).vals.slice(0,L).reduce((a,c)=>a+c,0)),backgroundColor:'#d4a72c'}]}})}

function fcData(){const s=S.fs,v=series(S.item);const f=forecast(v,s.method,s.n).map(x=>x*scenMul[s.scen]);return {v,f}}

// ---- trial balance, statements, ratios, PDF
const TY=['ca','nca','cl','ncl','eq','rev','cogs','opx'];
const RULES=[['nca',/accumulated|مجمع/i],['ca',/prepaid|مقدم(?!ا)|مدفوع مقدم/i],['ncl',/long.?term|loan|mortgage|end of service|قرض|نهاية الخدمة/i],['cl',/payable|accrued|\bvat\b|unearned|دائن|موردين|مستحق|ضريبة/i],
 ['opx',/expense|salar|wage|rent|utilit|marketing|depreciation|مصروف|مصاريف|رواتب|إيجار|تسويق|اهلاك|إهلاك/i],['cogs',/cogs|cost of|purchases|تكلفة|مشتريات/i],
 ['eq',/capital|retained|reserve|owner|equity|drawings|رأس المال|أرباح مبقاة|احتياطي|جاري/i],['rev',/revenue|sales|income|إيراد|مبيعات|دخل/i],
 ['nca',/equipment|building|vehicle|furniture|land|fixed|property|intangible|accumulated|معدات|مباني|سيارات|أثاث|أراضي|أصول ثابتة|مجمع/i],['ca',/cash|bank|receivable|inventory|stock|advance|نقد|بنك|مدين|عملاء|مخزون|خزينة|ذمم/i]];
function guessType(label,d,c){for(const [ty,re] of RULES)if(re.test(label))return ty;return d>=c?'opx':'rev'}
function tbFromGrid(grid){const rows=[];
 for(const r of grid){if(!r)continue;const label=String(r[0]??'').trim();if(!label)continue;const ns=r.slice(1).map(numRaw).filter(isFinite);if(!ns.length)continue;
  let d,c;if(r.slice(1).filter(x=>x!==''&&x!=null).length>=2&&ns.length>=2){d=Math.abs(ns[0]);c=Math.abs(ns[1])}else{d=ns[0]>0?ns[0]:0;c=ns[0]<0?-ns[0]:0}
  if(/total|الإجمالي|المجموع/i.test(label))continue;rows.push({label,d,c,type:guessType(label,d,c)})}
 return rows.length?{rows}:null}
function sampleTB(){const R=[['Cash / النقدية',310000,0],['Accounts receivable / العملاء',250000,0],['Inventory / المخزون',300000,0],['Equipment / المعدات',800000,0],['Accumulated depreciation / مجمع الإهلاك',0,80000],
 ['Accounts payable / الموردين',0,110000],['Accrued expenses payable / مصروفات مستحقة',0,30000],['Bank loan long-term / قرض بنكي طويل الأجل',0,200000],['Capital / رأس المال',0,600000],['Retained earnings / أرباح مبقاة',0,200000],
 ['Sales revenue / إيرادات المبيعات',0,1200000],['Cost of sales / تكلفة المبيعات',500000,0],['Salaries expense / الرواتب',150000,0],['Rent expense / الإيجار',40000,0],['Depreciation expense / مصروف الإهلاك',40000,0],['Marketing expense / التسويق',30000,0]];
 return {rows:R.map(([label,d,c])=>({label,d,c,type:guessType(label,d,c)}))}}
function tbCalc(){const tb=S.tb;const sum=k=>tb.rows.filter(r=>r.type===k).reduce((a,r)=>a+((['ca','nca','cogs','opx'].includes(k))?r.d-r.c:r.c-r.d),0);
 const o={};TY.forEach(k=>o[k]=sum(k));o.td=tb.rows.reduce((a,r)=>a+r.d,0);o.tc=tb.rows.reduce((a,r)=>a+r.c,0);
 o.assets=o.ca+o.nca;o.liabs=o.cl+o.ncl;o.gp=o.rev-o.cogs;o.ni=o.gp-o.opx;o.equityTotal=o.eq+o.ni;
 const inv=tb.rows.filter(r=>r.type==='ca'&&/inventory|stock|مخزون/i.test(r.label)).reduce((a,r)=>a+r.d-r.c,0);
 const dv=(a,b)=>b?a/b:NaN;o.wc=o.ca-o.cl;o.cr=dv(o.ca,o.cl);o.qr=dv(o.ca-inv,o.cl);o.de=dv(o.liabs,o.equityTotal);o.er=dv(o.equityTotal,o.assets)*100;o.gm=dv(o.gp,o.rev)*100;o.nm=dv(o.ni,o.rev)*100;o.roa=dv(o.ni,o.assets)*100;o.roe=dv(o.ni,o.equityTotal)*100;
 o.chk=o.assets-(o.liabs+o.equityTotal);return o}

// ---- accounting workbook import: chart of accounts, trial balance, journal
const num0=v=>{const n=numRaw(v);return isFinite(n)?n:0};
function sniffSheet(grid){
 for(let i=0;i<Math.min(15,grid.length);i++){const r=(grid[i]||[]).map(x=>String(x??'').trim());
  const has=(...ws)=>r.some(c=>ws.some(w=>c.includes(w)));
  const cntD=r.filter(c=>c==='مدين'||/^debit$/i.test(c)).length,cntC=r.filter(c=>c==='دائن'||/^credit$/i.test(c)).length;
  if(has('كود')&&has('اسم')&&(has('تصنيف')||has('الطبيعة')||has('classification','nature')))return{kind:'coa',hdr:i};
  if(has('كود')&&(has('رقم القيد')||(has('التاريخ')&&has('البيان')))&&cntD>=1&&cntC>=1)return{kind:'je',hdr:i};
  if(has('كود')&&cntD>=2&&cntC>=2)return{kind:'tb',hdr:i}}
 return null}
function parseCOA(grid,hdr){const H=(grid[hdr]||[]).map(x=>String(x??'').trim());
 const col=(...ws)=>H.findIndex(c=>ws.some(w=>c.includes(w)));
 const ci=col('كود','ode'),ni=col('اسم','ame'),li=col('المستوى','evel'),pi=col('الحساب الرئيسي','arent'),ki=col('التصنيف','lass'),ti=col('الطبيعة','ature'),yi=col('النوع','ype');
 const accs=[];let empty=0;
 for(let i=hdr+1;i<grid.length&&empty<10;i++){const r=grid[i]||[];const code=String(r[ci]??'').trim();
  if(!code){empty++;continue}empty=0;if(!/^[0-9A-Za-z.\-]+$/.test(code))continue;
  accs.push({code,name:String(r[ni]??'').trim(),level:+r[li]||0,parent:String(r[pi]??'').trim(),cls:String(r[ki]??'').trim(),nature:String(r[ti]??'').trim(),kind:String(r[yi]??'').trim()})}
 return accs}
function parseTBSheet(grid,hdr){const H=(grid[hdr]||[]).map(x=>String(x??'').trim());
 const ci=H.findIndex(c=>c.includes('كود')||/code/i.test(c));
 let ni=H.findIndex((c,i)=>i>ci&&(c.includes('اسم')||/name/i.test(c)));if(ni<0)ni=ci+1;
 const dc=[],cc=[];H.forEach((c,i)=>{if(c==='مدين'||/^debit/i.test(c))dc.push(i);if(c==='دائن'||/^credit/i.test(c))cc.push(i)});
 const G=(grid[hdr-1]||[]).map(x=>String(x??''));
 const pairs=dc.map((d,k)=>({d,c:cc[k],lbl:String(G[d]||'')}));
 const rows=[];let empty=0;
 for(let i=hdr+1;i<grid.length&&empty<10;i++){const r=grid[i]||[];const code=String(r[ci]??'').trim();
  if(!code){empty++;continue}empty=0;if(!/^[0-9A-Za-z.\-]+$/.test(code))continue;
  const vals=pairs.map(p=>({d:num0(r[p.d]),c:num0(r[p.c]),lbl:p.lbl}));
  const o={code,name:String(r[ni]??'').trim(),open:{d:0,c:0},mov:{d:0,c:0},close:{d:0,c:0}};
  if(vals.some(v=>v.lbl)){const fl=re=>vals.find(v=>re.test(v.lbl));
   const op=fl(/افتتاح|opening/i),mv=fl(/حركة|movement|period/i),cl=fl(/ختامي|closing/i);
   if(op)o.open=op;if(mv)o.mov=mv;o.close=cl||mv||vals[vals.length-1];if(!mv)o.mov=o.close}
  else if(vals.length>=3){o.open=vals[0];o.mov=vals[1];o.close=vals[2]}
  else if(vals.length===2){o.mov=vals[0];o.close=vals[1]}
  else if(vals.length===1){o.mov=vals[0];o.close=vals[0]}
  rows.push(o)}
 return rows}
function parseJE(grid,hdr){const H=(grid[hdr]||[]).map(x=>String(x??'').trim());
 const col=(...ws)=>H.findIndex(c=>ws.some(w=>c.includes(w)));
 const ei=col('رقم القيد','entry'),ci=col('كود الحساب','كود','ode');
 const di=H.findIndex(c=>c==='مدين'||/^debit/i.test(c)),ki=H.findIndex(c=>c==='دائن'||/^credit/i.test(c));
 const rows=[];let empty=0;
 for(let i=hdr+1;i<grid.length&&empty<10;i++){const r=grid[i]||[];
  const code=String(r[ci]??'').trim(),d=num0(r[di]),c=num0(r[ki]),en=String(r[ei]??'').trim();
  if(!code&&!d&&!c){empty++;continue}empty=0;if(code)rows.push({en,code,d,c})}
 return rows}
const longestPrefix=(code,codes)=>{let b='';for(const c of codes)if(c!==code&&code.startsWith(c)&&c.length>b.length)b=c;return b};
function mapClass(a){const g=a.grp||'';
 if(/أصول|اصول|asset/i.test(a.cls)){if(/متداول|current/i.test(g)||/^11/.test(a.code))return 'ca';return 'nca'}
 if(/خصوم|التزام|liabilit/i.test(a.cls)){if(/متداول|current/i.test(g)||/^21/.test(a.code))return 'cl';if(/طويل|long/i.test(g)||/^22/.test(a.code))return 'ncl';return 'cl'}
 if(/حقوق|ملكية|equity|capital/i.test(a.cls))return 'eq';
 if(/إيراد|ايراد|revenue|income/i.test(a.cls))return 'rev';
 if(/تكلف|تكاليف|cogs|cost of/i.test(a.cls))return 'cogs';
 if(/مصروف|مصاريف|expense/i.test(a.cls))return 'opx';
 if(/^1/.test(a.code))return /^11/.test(a.code)?'ca':'nca';
 if(/^2/.test(a.code))return /^22/.test(a.code)?'ncl':'cl';
 if(/^3/.test(a.code))return 'eq';if(/^4/.test(a.code))return 'rev';if(/^5/.test(a.code))return 'cogs';if(/^6/.test(a.code))return 'opx';
 return guessType(a.name||'',1,0)}
function importAccounting(wb,fileName){const ar=S.lang==='ar';
 const found=[];
 for(const n of wb.SheetNames){try{const grid=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:''});const sn=sniffSheet(grid);if(sn)found.push({name:n,grid,hdr:sn.hdr,kind:sn.kind})}catch(e){}}
 const pick=(kind,re)=>{const l=found.filter(f=>f.kind===kind);return l.find(f=>re.test(f.name))||l[0]};
 const coaS=pick('coa',/شجرة|دليل|chart/i),tbS=pick('tb',/ميزان|trial/i),jeS=pick('je',/قيود|يومية|journal/i);
 if(!coaS&&!tbS&&!jeS)return null;
 const issues=[];const I=(lvl,m)=>issues.push({lvl,m});
 let chart=coaS?parseCOA(coaS.grid,coaS.hdr):[];
 const cntc={};chart.forEach(a=>cntc[a.code]=(cntc[a.code]||0)+1);
 const dups=Object.keys(cntc).filter(k=>cntc[k]>1);
 if(dups.length){I('err',(ar?'أكواد مكررة في الشجرة (أُبقي الأول): ':'Duplicate codes in the chart (kept first): ')+dups.slice(0,5).join('، '));chart=chart.filter((a,i,arr)=>arr.findIndex(x=>x.code===a.code)===i)}
 const codes=new Set(chart.map(a=>a.code));
 let fixedP=0;
 for(const a of chart){
  if(a.parent&&!codes.has(a.parent)){const p=longestPrefix(a.code,codes);if(p){a.parent=p;fixedP++}else I('warn',(ar?'حساب بلا أب موجود في الشجرة: ':'Parent not found in chart for: ')+a.code+' '+(a.name||''))}
  else if(!a.parent){const p=longestPrefix(a.code,codes);if(p){a.parent=p;fixedP++}}}
 if(fixedP)I('ok',(ar?'استُكملت/صُحّحت روابط الحساب الرئيسي تلقائيًا لـ ':'Auto-filled or fixed parent links for ')+fixedP+(ar?' حسابًا':' accounts'));
 const hasCh=new Set();codes.forEach(c=>{codes.forEach(x=>{if(x!==c&&x.startsWith(c))hasCh.add(c)})});
 const leaves=chart.filter(a=>!hasCh.has(a.code));
 chart.forEach(a=>{if(hasCh.has(a.code)&&/فرعي/.test(a.kind))I('warn',(ar?'معلّم "فرعي" لكن تحته حسابات: ':'Marked sub-account but has children: ')+a.code+' '+(a.name||''))});
 const contra=/مخصص|مجمع|إطفاء|اطفاء|مسحوبات|مردودات|مسموحات|خصومات|غرامات|accumulat|allowance|provision|drawings|returns/i;
 chart.forEach(a=>{if(!a.nature||!a.cls)return;
  const dClass=/أصول|اصول|تكلف|تكاليف|مصروف|مصاريف|asset|expense|cost/i.test(a.cls);
  if(dClass&&/دائن/.test(a.nature)&&!contra.test(a.name))I('warn',(ar?'طبيعة "دائن" في تصنيف مدين — راجع الحساب: ':'Credit nature inside a debit class, review: ')+a.code+' '+(a.name||''));
  if(!dClass&&/مدين/.test(a.nature)&&!contra.test(a.name))I('warn',(ar?'طبيعة "مدين" في تصنيف دائن — راجع الحساب: ':'Debit nature inside a credit class, review: ')+a.code+' '+(a.name||''))});
 let tbRows=tbS?parseTBSheet(tbS.grid,tbS.hdr):[];
 const tbTot=tbRows.reduce((a,r)=>a+r.close.d+r.close.c,0);
 const je=jeS?parseJE(jeS.grid,jeS.hdr):[];
 let src='tb';
 if(je.length&&(!tbRows.length||tbTot===0)){src='je';
  const m={};je.forEach(l=>{(m[l.code]=m[l.code]||{d:0,c:0});m[l.code].d+=l.d;m[l.code].c+=l.c});
  tbRows=Object.keys(m).map(code=>{const a=chart.find(x=>x.code===code);const net=m[code].d-m[code].c;return{code,name:a?a.name:'',open:{d:0,c:0},mov:m[code],close:{d:Math.max(0,net),c:Math.max(0,-net)}}});
  I('info',(ar?'الميزان في الملف فارغ/صفر، فحُوسبت الأرصدة من قيود اليومية مباشرة':'Trial balance in the file is empty/zero, so balances were computed from the journal entries'))}
 if(je.length){const bal={};je.forEach(l=>{const k=l.en||'?';(bal[k]=bal[k]||{d:0,c:0});bal[k].d+=l.d;bal[k].c+=l.c});
  const bad=Object.keys(bal).filter(k=>Math.abs(bal[k].d-bal[k].c)>0.01);
  if(bad.length)I('err',(ar?'قيود غير متوازنة (رقم القيد): ':'Unbalanced journal entries (entry no.): ')+bad.slice(0,5).join('، '));
  if(chart.length){const notIn=[...new Set(je.filter(l=>!codes.has(l.code)).map(l=>l.code))];
   if(notIn.length)I('warn',(ar?'أكواد في القيود غير موجودة بالشجرة (أُضيفت وأُدرجت): ':'Journal codes missing from chart (added): ')+notIn.slice(0,5).join('، '));
   const ls0=new Set(leaves.map(a=>a.code));
   const onMain=[...new Set(je.filter(l=>codes.has(l.code)&&!ls0.has(l.code)).map(l=>l.code))];
   if(onMain.length)I('warn',(ar?'قيود مرحّلة على حساب رئيسي — القيد مُستبعد من الإجمالي، رحّله لحساب فرعي: ':'Journal lines posted to a main account, excluded from totals: ')+onMain.slice(0,5).join('، '))}}
 const byCode={};chart.forEach(a=>byCode[a.code]=a);
 const leafSet=new Set(leaves.map(a=>a.code));
 const grpOf=code=>{let a=byCode[code],g=0;
  while(a&&a.parent&&byCode[a.parent]&&g++<10){a=byCode[a.parent];if(a.level===2||String(a.code).length===2)return a.name||''}
  const p=[...codes].filter(x=>String(x).length===2&&code.startsWith(x))[0];return p?(byCode[p].name||''):''};
 const rows=[];
 for(const r of tbRows){
  if(chart.length){
   if(codes.has(r.code)){if(!leafSet.has(r.code))continue}
   else{const isPrefix=[...codes].some(x=>x.startsWith(r.code));if(isPrefix)continue;I('warn',(ar?'حساب بالميزان غير موجود بالشجرة (أُدرج كفرعي): ':'TB account missing from chart (treated as sub): ')+r.code+' '+(r.name||''))}}
  else if(r.code&&tbRows.some(x=>x.code!==r.code&&x.code.startsWith(r.code)))continue;
  const a=byCode[r.code]||{code:r.code,name:r.name,cls:'',nature:'',kind:''};
  rows.push({label:(r.code?r.code+' ':'')+(a.name||r.name||''),d:r.close.d,c:r.close.c,od:r.open.d,oc:r.open.c,type:mapClass({...a,grp:grpOf(r.code)})})}
 if(!rows.length)return null;
 const td=rows.reduce((a,r)=>a+r.d,0),tc=rows.reduce((a,r)=>a+r.c,0);
 if(Math.abs(td-tc)>0.5)I('err',(ar?'ميزان الحسابات الفرعية غير متوازن، فرق: ':'Sub-account trial balance not balanced, difference: ')+Math.abs(td-tc).toLocaleString('en-US'));
 const sheets=found.map(f=>f.name);
 return{tb:{rows},acc:{fileName,sheets,accounts:chart.length,mains:chart.length-leaves.length,subs:leaves.length,issues,src}}}
function accCard(){const a=S.acc;if(!a)return'';const ar=S.lang==='ar';const ic={ok:'✅',warn:'⚠️',err:'⛔',info:'ℹ️'};
 return `<div class="card"><b>${ar?'تقرير فحص الحسابات':'Chart & data check'}</b>
 <p class="note">${ar?'الملف':'File'}: ${a.fileName} — ${ar?'الأوراق المقروءة':'Sheets detected'}: ${a.sheets.join('، ')} — ${a.accounts} ${ar?'حسابًا':'accounts'} (${a.mains} ${ar?'رئيسي':'main'} / ${a.subs} ${ar?'فرعي':'sub'})، ${ar?'والإجماليات تُحسب من الفرعية فقط لتفادي الازدواج':'totals are computed from sub-accounts only to avoid double counting'}.</p>
 ${a.issues.length?`<div class="scroll"><table>${a.issues.map(i=>`<tr><td>${ic[i.lvl]||'ℹ️'}</td><td>${i.m}</td></tr>`).join('')}</table></div>`:`<p class="note fav">${ar?'✓ لا مشاكل: الشجرة متسقة والميزان متوازن':'✓ No issues: chart is consistent and the balance balances'}</p>`}</div>`}
function cfCalc(){const c=tbCalc(),rows=S.tb.rows;
 const depRe=/إهلاك|اهلاك|إطفاء|اطفاء|depreciat|amortiz/i;
 const dep=rows.filter(r=>['cogs','opx'].includes(r.type)&&depRe.test(r.label)).reduce((a,r)=>a+r.d-r.c,0);
 const bal=r=>['ca','nca'].includes(r.type)?r.d-r.c:r.c-r.d;
 const opn=r=>['ca','nca'].includes(r.type)?(r.od||0)-(r.oc||0):(r.oc||0)-(r.od||0);
 const cashRe=/نقد|خزين|بنك|ودائع|cash|bank/i;
 const isCash=r=>r.type==='ca'&&cashRe.test(r.label);
 const dlt=k=>rows.filter(r=>r.type===k).reduce((a,r)=>a+(bal(r)-opn(r)),0);
 const dCA=rows.filter(r=>r.type==='ca'&&!isCash(r)).reduce((a,r)=>a+(bal(r)-opn(r)),0);
 const dCL=dlt('cl'),dNCA=dlt('nca'),dNCL=dlt('ncl'),dEQ=dlt('eq');
 const oper=c.ni+dep-dCA+dCL,inv=-(dNCA+dep),fin=dNCL+dEQ,net=oper+inv+fin;
 const cash0=rows.filter(isCash).reduce((a,r)=>a+opn(r),0),cash1=rows.filter(isCash).reduce((a,r)=>a+bal(r),0);
 const hasOpen=rows.some(r=>(r.od||0)||(r.oc||0));
 return{ni:c.ni,dep,dCA,dCL,oper,inv,fin,net,cash0,cash1,chk:cash0+net-cash1,hasOpen}}
function cfCard(){if(!S.tb)return'';const ar=S.lang==='ar';const f=cfCalc();
 const rw=(l,v,b)=>b?`<tr><th>${l}</th><th>${fmt(v)}</th></tr>`:`<tr><td>${l}</td><td>${fmt(v)}</td></tr>`;
 return `<div class="card scroll"><b>${ar?'قائمة التدفقات النقدية (الطريقة غير المباشرة)':'Cash flow statement (indirect method)'}</b>
 <table>${rw(ar?'صافي الربح':'Net income',f.ni)}${rw(ar?'يُضاف: الإهلاك والإطفاء':'Add back: depreciation & amortization',f.dep)}${rw(ar?'التغير في الأصول المتداولة غير النقدية':'Change in non-cash current assets',-f.dCA)}${rw(ar?'التغير في الخصوم المتداولة':'Change in current liabilities',f.dCL)}${rw(ar?'التدفق النقدي التشغيلي':'Operating cash flow',f.oper,1)}${rw(ar?'التدفق النقدي الاستثماري (صافي التغير في الأصول غير المتداولة)':'Investing cash flow (net change in non-current assets)',f.inv,1)}${rw(ar?'التدفق النقدي التمويلي':'Financing cash flow',f.fin,1)}${rw(ar?'صافي التغير في النقدية':'Net change in cash',f.net,1)}${rw(ar?'نقدية أول المدة':'Opening cash',f.cash0)}${rw(ar?'نقدية آخر المدة':'Closing cash',f.cash1,1)}</table>
 <p class="note ${Math.abs(f.chk)<0.5?'fav':'unf'}">${ar?'فحص: أول المدة + التغير − آخر المدة':'Check: opening + change − closing'} = ${fmt(f.chk)}</p>
 <p class="note">${ar?'افتراضات: طريقة غير مباشرة؛ التغير في الأصول غير المتداولة بعد استبعاد الإهلاك يُعامل استثمارًا، والتغير في الخصوم طويلة الأجل وحقوق الملكية (عدا صافي الربح) تمويلًا.':'Assumptions: indirect method; change in non-current assets net of depreciation is treated as investing, and change in long-term liabilities and equity (other than net income) as financing.'}${f.hasOpen?'':(ar?' الأرصدة الافتتاحية غير متوفرة في الملف فاعتُبرت صفرًا.':' Opening balances were not found in the file and were assumed zero.')}</p></div>`}

const f2=n=>isFinite(n)?Number(n).toLocaleString('en-US',{maximumFractionDigits:2}):'-';
views.tb=function(){const tb=S.tb;
 return `<div class="card"><div class="row"><label>${t('tbfile')}<input type="file" id="tbf" accept=".xlsx,.xls,.csv,.pdf"></label><button class="btn" id="tbs">${t('tbsample')}</button></div><p class="note">${t('tbhint')}</p></div>`+
 (tb?(()=>{const c=tbCalc();const ok=Math.abs(c.td-c.tc)<0.5;
  return `<div class="kpis"><div class="kpi">${t('debit')}<b>${fmt(c.td)}</b></div><div class="kpi">${t('credit')}<b>${fmt(c.tc)}</b></div><div class="kpi ${ok?'pos':'neg'}">${ok?t('balanced'):t('notbal')}<b>${fmt(c.td-c.tc)}</b></div></div>${accCard()}
  <div class="card scroll"><table id="tbt"><tr><th>${t('account')}</th><th>${t('acctype')}</th><th>${t('debit')}</th><th>${t('credit')}</th></tr>${tb.rows.map((r,i)=>`<tr><td>${r.label}</td><td><select data-i="${i}" class="tys">${TY.map(k=>`<option value="${k}" ${r.type===k?'selected':''}>${t(k)}</option>`).join('')}</select></td><td>${fmt(r.d)}</td><td>${fmt(r.c)}</td></tr>`).join('')}<tr><th>${t('total')}</th><th></th><th>${fmt(c.td)}</th><th>${fmt(c.tc)}</th></tr></table></div>
  <div class="card"><canvas id="c1"></canvas></div><div class="row"><button class="btn pri" id="tbx">${t('opx')}</button></div>`})():'')};
views.bs=function(){if(!S.tb)return `<div class="card">${t('notb')}</div>`;const c=tbCalc();const ok=Math.abs(c.chk)<0.5;
 const kp=(k,v,pct)=>`<div class="kpi">${t(k)}<b>${pct?f2(v)+'%':f2(v)}</b></div>`;
 return `<div class="kpis">${kp('cr',c.cr)}${kp('qr',c.qr)}${kp('wc',c.wc)}${kp('de',c.de)}${kp('er',c.er,1)}${kp('gm',c.gm,1)}${kp('nm',c.nm,1)}${kp('roa',c.roa,1)}${kp('roe',c.roe,1)}</div>
 <div class="card scroll"><b>${t('is')}</b><table><tr><td>${t('rev')}</td><td>${fmt(c.rev)}</td></tr><tr><td>${t('cogs')}</td><td>${fmt(c.cogs)}</td></tr><tr><th>${t('gp')}</th><th>${fmt(c.gp)}</th></tr><tr><td>${t('opx')}</td><td>${fmt(c.opx)}</td></tr><tr><th>${t('ni')}</th><th>${fmt(c.ni)}</th></tr></table></div>
 <div class="card scroll"><b>${t('bsheet')}</b><table><tr><td>${t('ca')}</td><td>${fmt(c.ca)}</td></tr><tr><td>${t('nca')}</td><td>${fmt(c.nca)}</td></tr><tr><th>${t('assets')}</th><th>${fmt(c.assets)}</th></tr>
 <tr><td>${t('cl')}</td><td>${fmt(c.cl)}</td></tr><tr><td>${t('ncl')}</td><td>${fmt(c.ncl)}</td></tr><tr><th>${t('liabs')}</th><th>${fmt(c.liabs)}</th></tr><tr><td>${t('eq')}</td><td>${fmt(c.eq)}</td></tr><tr><td>${t('ni')}</td><td>${fmt(c.ni)}</td></tr><tr><th>${t('equity')}</th><th>${fmt(c.equityTotal)}</th></tr></table>
 <p class="note ${ok?'fav':'unf'}">${t('check')}: ${fmt(c.chk)}</p></div>
 ${cfCard()}
 <div class="card"><canvas id="c1"></canvas></div><div class="card"><canvas id="c2"></canvas></div><div class="row"><button class="btn pri" id="bsx">${t('opx')}</button></div>`};
const PAL=['#14285a','#d4a72c','#3b6ea5','#8c6d1f','#5b6b8f','#b3261e','#2e9e6f','#7a4fa3','#5b6b67','#a0522d'];
function wireExtra(){const $=id=>document.getElementById(id);
 if(S.tab==='fz'){document.querySelectorAll('.fzi').forEach(i=>i.oninput=e=>{S.fz[e.target.dataset.k]=e.target.value;fzRender()});$('fzt').onchange=e=>{S.fz.type=e.target.value;Object.assign(S.fz,ACT[e.target.value].p,{tgt:Math.round(ACT[e.target.value].p.cap*0.6)});render()};fzRender()}
 if(S.tab==='tb'){$('tbs').onclick=()=>{S.tb=sampleTB();S.acc=null;render()};$('tbf').onchange=async e=>{try{const f=e.target.files[0];let grid;if(/\.pdf$/i.test(f.name)){const d=await parsePDF(await f.arrayBuffer());grid=d?d.rows.map(r=>[r.label,...r.vals]):null}else{const wb=XLSX.read(await f.arrayBuffer());const imp=importAccounting(wb,f.name);if(imp){S.tb=imp.tb;S.acc=imp.acc;render();return}grid=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:''})}
   const tb=grid&&tbFromGrid(grid);if(!tb){alert(S.lang==='ar'?'ما قدرت أقرأ ميزان من الملف':'Could not read a trial balance from this file');return}S.tb=tb;S.acc=null;render()}catch(er){alert(er.message)}};
  if(S.tb){document.querySelectorAll('.tys').forEach(sel=>sel.onchange=e=>{S.tb.rows[+e.target.dataset.i].type=e.target.value;render()});
   const by={};TY.forEach(k=>by[k]={d:0,c:0});S.tb.rows.forEach(r=>{by[r.type].d+=r.d;by[r.type].c+=r.c});
   chart('c1',{type:'bar',data:{labels:TY.map(t),datasets:[{label:t('debit'),data:TY.map(k=>by[k].d),backgroundColor:'#14285a'},{label:t('credit'),data:TY.map(k=>by[k].c),backgroundColor:'#d4a72c'}]}});
   $('tbx').onclick=()=>exportXlsx([[t('account'),t('acctype'),t('debit'),t('credit')],...S.tb.rows.map(r=>[r.label,t(r.type),r.d,r.c])],'trial-balance')}}
 if(S.tab==='bs'&&S.tb){const c=tbCalc();
  chart('c1',{type:'doughnut',data:{labels:[t('ca'),t('nca')],datasets:[{data:[c.ca,c.nca],backgroundColor:PAL}]},options:{plugins:{title:{display:true,text:t('assets')}}}});
  chart('c2',{type:'doughnut',data:{labels:[t('cl'),t('ncl'),t('eq'),t('ni')],datasets:[{data:[c.cl,c.ncl,c.eq,c.ni].map(v=>Math.max(0,v)),backgroundColor:PAL}]},options:{plugins:{title:{display:true,text:t('liabs')+' + '+t('equity')}}}});
  $('bsx').onclick=()=>exportXlsx([['',''],[t('rev'),c.rev],[t('cogs'),c.cogs],[t('gp'),c.gp],[t('opx'),c.opx],[t('ni'),c.ni],[],[t('assets'),c.assets],[t('liabs'),c.liabs],[t('equity'),c.equityTotal],[],[t('cr'),c.cr],[t('qr'),c.qr],[t('wc'),c.wc],[t('de'),c.de],[t('er')+' %',c.er],[t('gm')+' %',c.gm],[t('nm')+' %',c.nm],[t('roa')+' %',c.roa],[t('roe')+' %',c.roe]],'statements')}
 if(S.tab==='dash'&&S.data){const rows=S.data.rows;
  chart('c3',{type:'doughnut',data:{labels:rows.map(r=>r.label),datasets:[{data:rows.map(r=>Math.abs(r.vals.reduce((a,b)=>a+b,0))),backgroundColor:PAL}]},options:{plugins:{title:{display:true,text:t('share')}}}});
  chart('c4',{type:'bar',data:{labels:S.data.periods,datasets:rows.map((r,i)=>({label:r.label,data:r.vals,backgroundColor:PAL[i%PAL.length]}))},options:{plugins:{title:{display:true,text:t('stack')}},scales:{x:{stacked:true},y:{stacked:true}}}})}}

// ---- feasibility study
const FZL={ar:{tab:'دراسة الجدوى',type:'نوع النشاط',act:'اسم المشروع',cap:'رأس المال (المبلغ المستثمر)',hc:'عدد الموظفين',sal:'متوسط الراتب الشهري',rent:'الإيجار الشهري',oth:'مصروفات ثابتة أخرى شهرياً',price:'سعر البيع للوحدة',vc:'التكلفة المتغيرة للوحدة',units:'المبيعات المتوقعة شهرياً في السنة 1',gr:'نمو المبيعات سنوياً %',inf:'زيادة التكاليف الثابتة سنوياً %',tax:'ضريبة/زكاة على الربح %',disc:'معدل الخصم %',tgt:'هدف الربح السنوي (السنة 1)',
 yr:'السنة',u:'الكميات',rev:'الإيراد',vcost:'التكلفة المتغيرة',fcost:'التكاليف الثابتة',np:'صافي الربح المتوقع',cum:'التراكمي (بعد رأس المال)',beu:'نقطة التعادل (وحدات/شهر)',ber:'نقطة التعادل (إيراد/شهر)',bem:'فترة الاسترداد (شهر)',roi:'متوسط العائد السنوي على رأس المال %',npv:'صافي القيمة الحالية',irr:'معدل العائد الداخلي %',cm:'هامش المساهمة للوحدة',tp:'السعر المطلوب لتحقيق الهدف',p1:'الربح المتوقع السنة 1',p5:'مجموع أرباح 5 سنوات',verdict:'الحكم',good:'مجدي: يسترد رأس المال خلال 5 سنوات وصافي القيمة الحالية موجب',bad:'غير مجدي بهذه الأرقام: راجع السعر أو التكاليف أو المبيعات',never:'لا يُسترد',note:'أرقام تقديرية من مدخلاتك وليست استشارة مالية. القيم الجاهزة لكل نشاط أمثلة للبداية فقط وليست أرقام سوق، عدّلها بأرقامك.',
 unitl:'وحدة القياس',presets:'القيم الجاهزة مثال لهذا النشاط، عدّلها بأرقامك',assetsT:'الأصول والبنود المعتادة في هذا النشاط',glossT:'شرح المصطلحات',pick:'اختر النشاط',
 h_cap:'كل المبلغ الذي ستضعه في المشروع: معدات، مخزون بداية، تجهيز، ورأس مال تشغيل.',h_hc:'العمالة الدائمة. تُضرب في متوسط الراتب لحساب الرواتب الشهرية.',h_rent:'إيجار المحل أو الأرض أو المصنع شهرياً. ضعه 0 لو تملك المكان.',h_oth:'كهرباء وإنترنت وتأمين وصيانة وغيرها، تُدفع حتى لو لم تبع شيئاً.',h_price:'ما يدفعه العميل مقابل وحدة واحدة.',h_vc:'ما يكلفك إنتاج أو شراء وحدة واحدة (مواد، شحن، عمولة). تزيد مع زيادة المبيعات.',h_units:'عدد الوحدات التي تتوقع بيعها كل شهر في السنة الأولى. كن متحفظاً.',h_gr:'كم تتوقع أن تزيد مبيعاتك كل سنة.',h_inf:'ارتفاع الإيجار والرواتب كل سنة.',h_tax:'اتركه 0 إذا لا تريد احتسابها.',h_disc:'العائد الذي تطلبه كحد أدنى (مثلاً عائد بديل آمن). يُستخدم لحساب صافي القيمة الحالية.',h_tgt:'الربح السنوي الذي تريده، لنحسب السعر اللازم.'},
 en:{tab:'Feasibility study',type:'Activity type',act:'Project name',cap:'Capital (amount invested)',hc:'Headcount',sal:'Average monthly salary',rent:'Monthly rent',oth:'Other monthly fixed costs',price:'Selling price per unit',vc:'Variable cost per unit',units:'Expected monthly sales in year 1',gr:'Annual sales growth %',inf:'Annual fixed-cost increase %',tax:'Tax / zakat on profit %',disc:'Discount rate %',tgt:'Target annual profit (year 1)',
 yr:'Year',u:'Quantity',rev:'Revenue',vcost:'Variable cost',fcost:'Fixed costs',np:'Expected net profit',cum:'Cumulative (after capital)',beu:'Break-even (units/month)',ber:'Break-even (revenue/month)',bem:'Payback period (months)',roi:'Average annual ROI %',npv:'Net present value',irr:'IRR %',cm:'Contribution per unit',tp:'Price needed for target',p1:'Expected profit, year 1',p5:'5-year total profit',verdict:'Verdict',good:'Feasible: capital is recovered within 5 years and NPV is positive',bad:'Not feasible with these numbers: review price, costs or sales',never:'Not recovered',note:'Estimates from your inputs, not financial advice. The ready values for each activity are starting examples, not market data. Replace them with your own numbers.',
 unitl:'Unit of measure',presets:'Ready values are an example for this activity. Replace them with your own numbers.',assetsT:'Typical assets and items in this activity',glossT:'Glossary',pick:'Choose activity',
 h_cap:'All the money you put into the project: equipment, opening stock, fit-out and working capital.',h_hc:'Permanent staff. Multiplied by average salary to get monthly payroll.',h_rent:'Rent for shop, land or plant per month. Enter 0 if you own the place.',h_oth:'Power, internet, insurance, maintenance and the like, paid even if you sell nothing.',h_price:'What the customer pays for one unit.',h_vc:'What one unit costs you to make or buy (materials, shipping, commission). Grows with sales.',h_units:'Units you expect to sell each month in year 1. Be conservative.',h_gr:'How much you expect sales to grow each year.',h_inf:'Yearly rise in rent and salaries.',h_tax:'Leave 0 if you do not want it included.',h_disc:'The minimum return you demand (for example a safe alternative). Used for net present value.',h_tgt:'The yearly profit you want, so the tool can work out the price needed.'}};
const fl=k=>FZL[S.lang][k];
const ACT={
 trade:{ar:'تجاري (تجزئة / جملة)',en:'Trade (retail / wholesale)',u:['قطعة','piece'],p:{cap:100000,hc:2,sal:3000,rent:3000,oth:1500,price:100,vc:70,units:600,gr:8,inf:3},
  as:['مخزون بضاعة','تجهيز المحل ورفوف','نظام كاشير','سيارة توصيل','تأمين إيجار وتراخيص'],ae:['Opening stock','Shop fit-out and shelving','POS system','Delivery vehicle','Rent deposit and licenses']},
 industrial:{ar:'صناعي',en:'Industrial / manufacturing',u:['وحدة منتجة','unit produced'],p:{cap:500000,hc:8,sal:3500,rent:8000,oth:6000,price:50,vc:28,units:4000,gr:10,inf:3},
  as:['آلات ومعدات الإنتاج','مواد خام أولية','تجهيز المصنع','ترخيص صناعي','مستودع وتعبئة'],ae:['Production machinery','Initial raw materials','Plant fit-out','Industrial license','Warehouse and packing']},
 agri:{ar:'زراعي',en:'Agricultural',u:['كجم','kg'],p:{cap:300000,hc:5,sal:2500,rent:5000,oth:4000,price:10,vc:5,units:15000,gr:5,inf:3},
  as:['أرض أو إيجار أرض','بئر وري','بذور وأسمدة','جرارات ومعدات','تبريد وتخزين'],ae:['Land or land lease','Well and irrigation','Seeds and fertilizer','Tractors and equipment','Cold storage']},
 contracting:{ar:'مقاولات',en:'Contracting',u:['مشروع','project'],p:{cap:200000,hc:6,sal:4500,rent:4000,oth:5000,price:150000,vc:120000,units:2,gr:5,inf:3},
  as:['معدات وعدد','سيارات نقل','مواد مخزنة','ضمانات بنكية وتأمين','تصنيف وتراخيص'],ae:['Tools and equipment','Transport vehicles','Stored materials','Bank guarantees and insurance','Classification and licenses']},
 services:{ar:'خدمات',en:'Services',u:['خدمة','service'],p:{cap:60000,hc:3,sal:4000,rent:3000,oth:1500,price:500,vc:100,units:80,gr:10,inf:3},
  as:['أجهزة ومكتب','برامج وتراخيص','تسويق افتتاحي','تأمين إيجار'],ae:['Computers and office','Software and licenses','Launch marketing','Rent deposit']},
 food:{ar:'مطاعم وأغذية',en:'Food and restaurants',u:['وجبة','meal'],p:{cap:150000,hc:6,sal:2500,rent:8000,oth:4000,price:35,vc:14,units:4000,gr:6,inf:3},
  as:['معدات المطبخ','ديكور وتجهيز','مخزون مواد غذائية','رخص صحية وبلدية','نظام كاشير'],ae:['Kitchen equipment','Decor and fit-out','Food stock','Health and municipal licenses','POS system']},
 tech:{ar:'برمجيات وتقنية',en:'Software / tech',u:['اشتراك','subscription'],p:{cap:80000,hc:4,sal:7000,rent:2000,oth:3000,price:300,vc:40,units:150,gr:15,inf:3},
  as:['أجهزة','استضافة وخوادم','تسويق','تراخيص برمجيات'],ae:['Hardware','Hosting and servers','Marketing','Software licenses']}};
const GLOSS={ar:[['رأس المال','المبلغ الذي تستثمره في البداية.'],['التكلفة الثابتة','تُدفع كل شهر مهما كانت المبيعات: إيجار، رواتب، كهرباء.'],['التكلفة المتغيرة','تزيد مع كل وحدة تبيعها: مواد، شحن، عمولات.'],['هامش المساهمة','سعر البيع ناقص التكلفة المتغيرة للوحدة. هو ما يغطي التكاليف الثابتة ثم يصبح ربحاً.'],['نقطة التعادل','أقل مبيعات شهرية لا تربح معها ولا تخسر: التكاليف الثابتة ÷ هامش المساهمة.'],['فترة الاسترداد','عدد الأشهر حتى تعود أرباحك التراكمية إلى مبلغ رأس المال.'],['العائد على رأس المال','متوسط الربح السنوي ÷ رأس المال.'],['صافي القيمة الحالية','مجموع أرباح السنوات الخمس بعد خصمها بمعدل الخصم ناقص رأس المال. موجب يعني أن المشروع يتفوق على عائدك المطلوب.'],['معدل العائد الداخلي','معدل الخصم الذي يجعل صافي القيمة الحالية صفراً. كلما زاد عن عائدك البديل كان المشروع أفضل.'],['رأس المال العامل','النقد اللازم لتشغيل الشهور الأولى قبل أن تدخل الإيرادات. أضفه إلى رأس المال.']],
 en:[['Capital','The money you invest at the start.'],['Fixed cost','Paid every month whatever you sell: rent, salaries, power.'],['Variable cost','Grows with each unit sold: materials, shipping, commissions.'],['Contribution margin','Selling price minus variable cost per unit. It pays the fixed costs first, then becomes profit.'],['Break-even','The lowest monthly sales with no profit and no loss: fixed costs ÷ contribution margin.'],['Payback period','Months until cumulative profit returns the capital.'],['Return on capital','Average yearly profit ÷ capital.'],['Net present value','Sum of the 5 yearly profits discounted at the discount rate, minus capital. Positive means the project beats your required return.'],['IRR','The discount rate that makes NPV zero. The more it exceeds your alternative return, the better.'],['Working capital','Cash needed to run the first months before revenue arrives. Add it to capital.']]};
const FZD={act:'',type:'trade',...ACT.trade.p,tax:0,disc:10,tgt:60000};
function fzCalc(){const z=S.fz||(S.fz={...FZD});const n=k=>+z[k]||0;const fixedM=n('hc')*n('sal')+n('rent')+n('oth');const cm=n('price')-n('vc');const yrs=[];let cum=-n('cap');const flows=[-n('cap')];
 for(let y=0;y<5;y++){const u=n('units')*12*Math.pow(1+n('gr')/100,y),rev=u*n('price'),vcst=u*n('vc'),fc=fixedM*12*Math.pow(1+n('inf')/100,y),pre=rev-vcst-fc,np=pre-Math.max(0,pre)*n('tax')/100;cum+=np;flows.push(np);yrs.push({y:y+1,u,rev,vcst,fc,np,cum})}
 const beu=cm>0?fixedM/cm:NaN;let bem=NaN;{let c=-n('cap');for(let m=1;m<=60&&!isFinite(bem);m++){const y=Math.floor((m-1)/12);const pm=yrs[y].np/12;const before=c;c+=pm;if(c>=0){bem=(m-1)+(pm>0?(-before)/pm:0)}}}
 const r=n('disc')/100;const npv=flows.reduce((a,f,i)=>a+f/Math.pow(1+r,i),0);
 const f=x=>flows.reduce((a,v,i)=>a+v/Math.pow(1+x,i),0);let irr=NaN;if(f(-0.99)>0&&f(10)<0){let lo=-0.99,hi=10;for(let i=0;i<100;i++){const m=(lo+hi)/2;if(f(m)>0)lo=m;else hi=m}irr=(lo+hi)/2*100}
 const roi=n('cap')?yrs.reduce((a,y)=>a+y.np,0)/5/n('cap')*100:NaN;const u1=n('units')*12;const tp=u1?n('vc')+(fixedM*12+n('tgt')/(1-n('tax')/100))/u1:NaN;
 return {z,fixedM,cm,yrs,beu,ber:beu*n('price'),bem,npv,irr,roi,tp,ok:isFinite(bem)&&bem<=60&&npv>0}}
views.fz=function(){const z=(S.fz||(S.fz={...FZD}));const A=ACT[z.type]||ACT.trade;const ul=A.u[S.lang==='ar'?0:1];
 const F=(k,type='number')=>`<label>${fl(k)}<input data-k="${k}" class="fzi" type="${type}" value="${z[k]}"><span class="note">${fl('h_'+k)||''}</span></label>`;
 const F2=(k,type='text')=>`<label>${fl(k)}<input data-k="${k}" class="fzi" type="${type}" value="${z[k]}"></label>`;
 return `<div class="card"><div class="row"><label>${fl('type')}<select id="fzt">${Object.keys(ACT).map(k=>`<option value="${k}" ${z.type===k?'selected':''}>${ACT[k][S.lang]}</option>`).join('')}</select></label>${F2('act')}</div>
 <p class="note">${fl('presets')} (${fl('unitl')}: ${ul})</p>
 <div class="card"><b>${fl('assetsT')}</b><div class="note">${(S.lang==='ar'?A.as:A.ae).join(' · ')}</div></div>
 <div class="row">${F('cap')}${F('hc')}${F('sal')}${F('rent')}${F('oth')}</div><div class="row">${F('price')}${F('vc')}${F('units')}${F('gr')}${F('inf')}${F('tax')}${F('disc')}${F('tgt')}</div></div><div id="fzr"></div>
 <div class="card"><b>${fl('glossT')}</b>${GLOSS[S.lang].map(([a,b])=>`<p class="note"><b>${a}:</b> ${b}</p>`).join('')}</div>`};
function fzRender(){const c=fzCalc();const el=document.getElementById('fzr');if(!el)return;destroy();
 el.innerHTML=`<div class="kpis"><div class="kpi pos">${fl('p1')}<b>${fmt(c.yrs[0].np)}</b></div><div class="kpi">${fl('p5')}<b>${fmt(c.yrs.reduce((a,y)=>a+y.np,0))}</b></div><div class="kpi">${fl('beu')}<b>${isFinite(c.beu)?fmt(c.beu):'-'}</b></div><div class="kpi">${fl('ber')}<b>${isFinite(c.ber)?fmt(c.ber):'-'}</b></div><div class="kpi">${fl('bem')}<b>${isFinite(c.bem)?f2(c.bem):fl('never')}</b></div><div class="kpi">${fl('cm')}<b>${f2(c.cm)}</b></div><div class="kpi">${fl('roi')}<b>${f2(c.roi)}%</b></div><div class="kpi">${fl('npv')}<b>${fmt(c.npv)}</b></div><div class="kpi">${fl('irr')}<b>${isFinite(c.irr)?f2(c.irr)+'%':'-'}</b></div><div class="kpi">${fl('tp')}<b>${f2(c.tp)}</b></div></div>
 <div class="card ${c.ok?'fav':'unf'}"><b>${fl('verdict')}: ${c.ok?fl('good'):fl('bad')}</b></div>
 <div class="card scroll"><table><tr><th>${fl('yr')}</th>${c.yrs.map(y=>`<th>${y.y}</th>`).join('')}</tr>${[['u','u'],['rev','rev'],['vcost','vcst'],['fcost','fc'],['np','np'],['cum','cum']].map(([l,k])=>`<tr><td>${fl(l)}</td>${c.yrs.map(y=>`<td>${fmt(y[k])}</td>`).join('')}</tr>`).join('')}</table></div>
 <div class="card"><canvas id="c1"></canvas></div><p class="note">${fl('note')}</p><div class="row"><button class="btn pri" id="fzx">${t('exp')}</button></div>`;
 chart('c1',{type:'bar',data:{labels:c.yrs.map(y=>fl('yr')+' '+y.y),datasets:[{label:fl('np'),data:c.yrs.map(y=>Math.round(y.np)),backgroundColor:'#14285a'},{type:'line',label:fl('cum'),data:c.yrs.map(y=>Math.round(y.cum)),borderColor:'#d4a72c'}]}});
 document.getElementById('fzx').onclick=()=>{const zz=c.z;const L=['cap','hc','sal','rent','oth','price','vc','units','gr','inf','tax','disc','tgt'];exportXlsx([[fl('act'),zz.act],[fl('type'),ACT[zz.type][S.lang]],...L.map(k=>[fl(k),+zz[k]]),[],[fl('p1'),c.yrs[0].np],[fl('p5'),c.yrs.reduce((a,y)=>a+y.np,0)],[fl('beu'),c.beu],[fl('ber'),c.ber],[fl('bem'),c.bem],[fl('roi'),c.roi],[fl('npv'),c.npv],[fl('irr'),c.irr],[fl('tp'),c.tp],[],[fl('yr'),1,2,3,4,5],...[['u','u'],['rev','rev'],['vcost','vcst'],['fcost','fc'],['np','np'],['cum','cum']].map(([l,k])=>[fl(l),...c.yrs.map(y=>Math.round(y[k]))])],'feasibility')}}
// ---- live Excel workbook with real formulas
function mkSheet(){const ws={};let mr=0,mc=0;return {ws,set(r,c,val,f){const cell={};if(typeof val==='number'){cell.t='n';cell.v=val}else if(val!=null){cell.t='s';cell.v=String(val)}if(f){cell.f=f;if(val==null)cell.t='n'}ws[XLSX.utils.encode_cell({r,c})]=cell;mr=Math.max(mr,r);mc=Math.max(mc,c)},
 row(r,arr){arr.forEach((v,i)=>{if(v!==undefined&&v!==null)this.set(r,i,v)})},done(){ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:mr,c:mc}});ws['!cols']=[{wch:38},...Array.from({length:mc},()=>({wch:16}))];return ws}}}
function exportFormulas(){const ar=S.lang==='ar';const L=(a,e)=>ar?a:e;const wb=XLSX.utils.book_new();const col=XLSX.utils.encode_col;
 const d=S.data||sample();const nP=d.periods.length,nI=d.rows.length;const last=col(nP);const iR=nI+3;
 const rd=r=>`Data!B${r}:${last}${r}`;
 const rm=mkSheet();[L('النخبة بلان - مصنف تحليل بالمعادلات','Elite Plan - live formula workbook'),'',L('كل الحسابات في هذا الملف معادلات حقيقية. غيّر الخلايا المدخلة وستتحدث كل الأوراق.','Every calculation in this file is a real formula. Change the input cells and every sheet updates.'),
  L('الخلايا المدخلة: ورقة Data (الأرقام)، Analysis العمود B (Revenue أو Cost)، Forecast الخلية B1 (معامل السيناريو)، Budget الخلية B1 (نسبة النمو %)، TrialBalance (الحساب والتصنيف ومدين ودائن)، Feasibility العمود B.','Input cells: Data sheet (numbers), Analysis column B (Revenue or Cost), Forecast cell B1 (scenario multiplier), Budget cell B1 (growth %), TrialBalance (account, class, debit, credit), Feasibility column B.'),
  L('تصنيفات ميزان المراجعة: ca أصول متداولة، nca أصول ثابتة، cl خصوم متداولة، ncl خصوم طويلة، eq حقوق ملكية، rev إيرادات، cogs تكلفة مبيعات، opx مصروفات.','Trial balance classes: ca current assets, nca fixed assets, cl current liabilities, ncl long-term liabilities, eq equity, rev revenue, cogs cost of sales, opx expenses.'),
  L('للتعلم: اضغط أي خلية حسابية لترى المعادلة في شريط الصيغة.','To learn: click any calculated cell to see its formula in the formula bar.'),L('أرقام تقديرية وليست استشارة مالية.','Estimates only, not financial advice.')].forEach((x,i)=>rm.set(i,0,x));XLSX.utils.book_append_sheet(wb,rm.done(),'ReadMe');
 const da=mkSheet();da.set(0,0,L('البند','Item'));d.periods.forEach((p,j)=>da.set(0,j+1,String(p)));d.rows.forEach((r,i)=>{da.set(i+1,0,r.label);r.vals.forEach((v,j)=>da.set(i+1,j+1,v))});
 da.set(iR-1,0,L('رقم الفترة','Period #'));for(let j=0;j<nP;j++)da.set(iR-1,j+1,j+1);XLSX.utils.book_append_sheet(wb,da.done(),'Data');
 const an=mkSheet();an.row(0,[L('البند','Item'),L('النوع (Revenue/Cost)','Type (Revenue/Cost)'),L('الإجمالي','Total'),L('المتوسط','Average'),L('النمو (أول إلى آخر)','Growth (first to last)'),L('حصة من الإجمالي','Share of total'),L('أعلى فترة','Peak period')]);
 d.rows.forEach((r,i)=>{const x=i+2;an.set(i+1,0,null,`Data!A${x}`);an.set(i+1,1,/cost|cogs|expense|salar|rent|market|تكلف|مصروف|رواتب|إيجار|تسويق/i.test(r.label)?'Cost':'Revenue');
  an.set(i+1,2,null,`SUM(${rd(x)})`);an.set(i+1,3,null,`AVERAGE(${rd(x)})`);an.set(i+1,4,null,`IF(Data!B${x}=0,0,(Data!${last}${x}-Data!B${x})/ABS(Data!B${x}))`);
  an.set(i+1,5,null,`IF(SUM(C$2:C$${nI+1})=0,0,C${x}/SUM(C$2:C$${nI+1}))`);an.set(i+1,6,null,`INDEX(Data!$B$1:$${last}$1,MATCH(MAX(${rd(x)}),${rd(x)},0))`)});
 an.set(nI+1,0,L('الإجمالي','Total'));an.set(nI+1,2,null,`SUM(C2:C${nI+1})`);an.set(nI+2,0,L('الصافي (إيرادات - تكاليف)','Net (Revenue - Cost)'));an.set(nI+2,2,null,`SUMIF(B2:B${nI+1},"Revenue",C2:C${nI+1})-SUMIF(B2:B${nI+1},"Cost",C2:C${nI+1})`);XLSX.utils.book_append_sheet(wb,an.done(),'Analysis');
 const H=6;const fc=mkSheet();fc.set(0,0,L('معامل السيناريو (1 أساسي، 1.1 متفائل، 0.9 متشائم)','Scenario multiplier (1 base, 1.1 best, 0.9 worst)'));fc.set(0,1,1);
 fc.set(2,0,L('اتجاه خطي (يتأثر بمعامل السيناريو)','Linear trend (uses scenario multiplier)'));fc.set(3,0,L('البند','Item'));for(let k=0;k<H;k++)fc.set(3,k+1,'F'+(k+1));
 d.rows.forEach((r,i)=>{const x=i+2;fc.set(4+i,0,null,`Data!A${x}`);for(let k=0;k<H;k++)fc.set(4+i,k+1,null,`$B$1*FORECAST(${nP+k+1},${rd(x)},Data!$B$${iR}:$${last}$${iR})`)});
 const m0=4+nI+2;fc.set(m0-1,0,L('متوسط متحرك 3 فترات (بدون سيناريو)','3-period moving average (no scenario)'));fc.set(m0,0,L('البند','Item'));for(let k=0;k<H;k++)fc.set(m0,k+1,'F'+(k+1));
 d.rows.forEach((r,i)=>{const x=i+2,rr=m0+1+i;fc.set(rr,0,null,`Data!A${x}`);const w=Math.min(3,nP);
  for(let k=0;k<H;k++){const parts=[];for(let q=w;q>=1;q--){const idx=k-q;if(idx<0)parts.push(`Data!${col(nP+idx+1)}${x}`);else parts.push(`${col(idx+1)}${rr+1}`)}fc.set(rr,k+1,null,`AVERAGE(${parts.join(',')})`)}});
 XLSX.utils.book_append_sheet(wb,fc.done(),'Forecast');
 const bu=mkSheet();bu.set(0,0,L('نسبة النمو % على الفعلي','Growth % over actual'));bu.set(0,1,S.bs?(+S.bs.g||5):5);bu.set(2,0,L('البند','Item'));d.periods.forEach((p,j)=>bu.set(2,j+1,'B-'+p));
 d.rows.forEach((r,i)=>{const x=i+2;bu.set(3+i,0,null,`Data!A${x}`);for(let j=0;j<nP;j++)bu.set(3+i,j+1,null,`Data!${col(j+1)}${x}*(1+$B$1/100)`)});
 bu.set(3+nI,0,L('الإجمالي','Total'));for(let j=0;j<nP;j++)bu.set(3+nI,j+1,null,`SUM(${col(j+1)}4:${col(j+1)}${3+nI})`);XLSX.utils.book_append_sheet(wb,bu.done(),'Budget');
 const va=mkSheet();va.row(0,[L('البند','Item'),L('الفعلي','Actual'),L('الموازنة','Budget'),L('الفرق','Variance'),L('الفرق (نسبة)','Variance ratio'),L('الحالة','Status')]);
 d.rows.forEach((r,i)=>{const x=i+2,bx=i+4,y=i+2;va.set(i+1,0,null,`Data!A${x}`);va.set(i+1,1,null,`SUM(${rd(x)})`);va.set(i+1,2,null,`SUM(Budget!B${bx}:${last}${bx})`);va.set(i+1,3,null,`B${y}-C${y}`);va.set(i+1,4,null,`IF(C${y}=0,0,D${y}/ABS(C${y}))`);
  va.set(i+1,5,null,`IF(Analysis!B${x}="Cost",IF(D${y}<=0,"Favorable","Unfavorable"),IF(D${y}>=0,"Favorable","Unfavorable"))`)});XLSX.utils.book_append_sheet(wb,va.done(),'Variance');
 const tb=(S.tb||sampleTB()).rows;const nT=tb.length;const tw=mkSheet();tw.row(0,[L('الحساب','Account'),L('التصنيف','Class'),L('مدين','Debit'),L('دائن','Credit')]);
 tb.forEach((r,i)=>{tw.set(i+1,0,r.label);tw.set(i+1,1,r.type);tw.set(i+1,2,r.d);tw.set(i+1,3,r.c)});
 tw.set(nT+1,0,L('الإجمالي','Total'));tw.set(nT+1,2,null,`SUM(C2:C${nT+1})`);tw.set(nT+1,3,null,`SUM(D2:D${nT+1})`);tw.set(nT+2,0,L('فحص التوازن','Balance check'));tw.set(nT+2,1,null,`IF(ROUND(C${nT+2}-D${nT+2},2)=0,"Balanced","NOT balanced")`);XLSX.utils.book_append_sheet(wb,tw.done(),'TrialBalance');
 const cls=`TrialBalance!$B$2:$B$${nT+1}`,dd=`TrialBalance!$C$2:$C$${nT+1}`,cc=`TrialBalance!$D$2:$D$${nT+1}`,nm=`TrialBalance!$A$2:$A$${nT+1}`;
 const dr=k=>`SUMIF(${cls},"${k}",${dd})-SUMIF(${cls},"${k}",${cc})`,cr=k=>`SUMIF(${cls},"${k}",${cc})-SUMIF(${cls},"${k}",${dd})`;
 const inv=`SUMIF(${nm},"*inventory*",${dd})-SUMIF(${nm},"*inventory*",${cc})+SUMIF(${nm},"*مخزون*",${dd})-SUMIF(${nm},"*مخزون*",${cc})`;
 const st=mkSheet();[[L('الإيرادات','Revenue'),cr('rev')],[L('تكلفة المبيعات','Cost of sales'),dr('cogs')],[L('مجمل الربح','Gross profit'),'B2-B3'],[L('المصروفات','Expenses'),dr('opx')],[L('صافي الربح','Net income'),'B4-B5'],['',''],
  [L('أصول متداولة','Current assets'),dr('ca')],[L('أصول ثابتة','Fixed assets'),dr('nca')],[L('إجمالي الأصول','Total assets'),'B8+B9'],[L('خصوم متداولة','Current liabilities'),cr('cl')],[L('خصوم طويلة الأجل','Long-term liabilities'),cr('ncl')],[L('إجمالي الخصوم','Total liabilities'),'B11+B12'],
  [L('حقوق الملكية (رأس المال والاحتياطي)','Equity (capital and reserves)'),cr('eq')],[L('حقوق الملكية شاملة صافي الربح','Equity incl. net income'),'B14+B6'],[L('فحص: الأصول - الخصوم - الملكية (يجب 0)','Check: Assets - Liabilities - Equity (should be 0)'),'B10-B13-B15'],['',''],
  [L('النسب','Ratios'),''],[L('نسبة التداول','Current ratio'),'IF(B11=0,"",B8/B11)'],[L('النسبة السريعة','Quick ratio'),`IF(B11=0,"",(B8-(${inv}))/B11)`],[L('رأس المال العامل','Working capital'),'B8-B11'],[L('الخصوم إلى الملكية','Debt to equity'),'IF(B15=0,"",B13/B15)'],
  [L('نسبة الملكية %','Equity ratio %'),'IF(B10=0,"",B15/B10*100)'],[L('هامش مجمل الربح %','Gross margin %'),'IF(B2=0,"",B4/B2*100)'],[L('هامش صافي الربح %','Net margin %'),'IF(B2=0,"",B6/B2*100)'],[L('العائد على الأصول %','Return on assets %'),'IF(B10=0,"",B6/B10*100)'],[L('العائد على الملكية %','Return on equity %'),'IF(B15=0,"",B6/B15*100)']].forEach((r,i)=>{if(r[0])st.set(i+1,0,r[0]);if(r[1])st.set(i+1,1,null,r[1])});
 XLSX.utils.book_append_sheet(wb,st.done(),'Statements');
 const z=S.fz||{...FZD};const A=ACT[z.type]||ACT.trade;const fz=mkSheet();
 const inp=[['type',L('نوع النشاط','Activity type'),A[S.lang]],['cap',fl('cap'),+z.cap],['hc',fl('hc'),+z.hc],['sal',fl('sal'),+z.sal],['rent',fl('rent'),+z.rent],['oth',fl('oth'),+z.oth],['price',fl('price'),+z.price],['vc',fl('vc'),+z.vc],['units',fl('units'),+z.units],['gr',fl('gr'),+z.gr],['inf',fl('inf'),+z.inf],['tax',fl('tax'),+z.tax],['disc',fl('disc'),+z.disc],['tgt',fl('tgt'),+z.tgt]];
 fz.set(0,0,L('دراسة الجدوى (خلايا العمود B مدخلات)','Feasibility study (column B cells are inputs)'));inp.forEach((r,i)=>{fz.set(i+1,0,r[1]);fz.set(i+1,1,r[2]);if(i>0)fz.set(i+1,2,fl('h_'+r[0]))});
 const R=(row,label,f)=>{fz.set(row-1,0,label);if(f)fz.set(row-1,1,null,f)};
 R(17,L('التكاليف الثابتة الشهرية','Monthly fixed costs'),'B4*B5+B6+B7');R(18,fl('cm'),'B8-B9');R(19,fl('beu'),'IF(B18>0,B17/B18,"n/a")');R(20,fl('ber'),'IF(ISNUMBER(B19),B19*B8,"n/a")');
 fz.set(21,0,fl('yr'));for(let y=0;y<5;y++)fz.set(21,y+1,y+1);
 const Y=(row,label,fn)=>{fz.set(row-1,0,label);for(let y=0;y<5;y++){const c=col(y+1),p=col(y);fz.set(row-1,y+1,null,fn(c,p,y))}};
 Y(23,fl('u'),c=>`$B$10*12*(1+$B$11/100)^(${c}$22-1)`);Y(24,fl('rev'),c=>`${c}23*$B$8`);Y(25,fl('vcost'),c=>`${c}23*$B$9`);Y(26,fl('fcost'),c=>`$B$17*12*(1+$B$12/100)^(${c}$22-1)`);
 Y(27,L('الربح قبل الضريبة','Profit before tax'),c=>`${c}24-${c}25-${c}26`);Y(28,fl('np'),c=>`${c}27-MAX(0,${c}27)*$B$13/100`);Y(29,fl('cum'),(c,p,y)=>y===0?`-$B$3+${c}28`:`${p}29+${c}28`);
 fz.set(29,0,L('التدفق النقدي (رأس المال ثم الأرباح)','Cash flow (capital, then profits)'));fz.set(29,1,null,'-B3');for(let y=0;y<5;y++)fz.set(29,y+2,null,`${col(y+1)}28`);
 R(32,fl('bem'),'IF(B29>=0,12*B3/B28,IF(C29>=0,12+12*(-B29)/C28,IF(D29>=0,24+12*(-C29)/D28,IF(E29>=0,36+12*(-D29)/E28,IF(F29>=0,48+12*(-E29)/F28,"Not recovered")))))');
 R(33,fl('roi'),'AVERAGE(B28:F28)/B3*100');R(34,fl('npv'),'NPV(B14/100,B28:F28)-B3');R(35,fl('irr'),'IFERROR(IRR(B30:G30)*100,"n/a")');R(36,fl('tp'),'IF(B10=0,"",B9+(B17*12+B15/(1-B13/100))/(B10*12))');
 R(37,fl('p1'),'B28');R(38,fl('p5'),'SUM(B28:F28)');R(39,fl('verdict'),'IF(AND(ISNUMBER(B32),B34>0),"Feasible","Not feasible")');
 XLSX.utils.book_append_sheet(wb,fz.done(),'Feasibility');
 wb.Workbook={CalcPr:{fullCalcOnLoad:true}};XLSX.writeFile(wb,'elite-plan-formulas.xlsx')}


// ---- standards reference (links only, official source)
const STD=[['IFRS 9','Financial Instruments','ifrs-9-financial-instruments'],['IFRS 15','Revenue from Contracts with Customers','ifrs-15-revenue-from-contracts-with-customers'],['IFRS 16','Leases','ifrs-16-leases'],['IFRS 18','Presentation and Disclosure in Financial Statements','ifrs-18-presentation-and-disclosure-in-financial-statements'],['IAS 1','Presentation of Financial Statements','ias-1-presentation-of-financial-statements'],['IAS 2','Inventories','ias-2-inventories'],['IAS 7','Statement of Cash Flows','ias-7-statement-of-cash-flows'],['IAS 8','Basis of Preparation of Financial Statements','ias-8-accounting-policies-changes-in-accounting-estimates-and-errors'],['IAS 10','Events after the Reporting Period','ias-10-events-after-the-reporting-period'],['IAS 12','Income Taxes','ias-12-income-taxes'],['IAS 16','Property, Plant and Equipment','ias-16-property-plant-and-equipment'],['IAS 19','Employee Benefits','ias-19-employee-benefits'],['IAS 21','The Effects of Changes in Foreign Exchange Rates','ias-21-the-effects-of-changes-in-foreign-exchange-rates'],['IAS 36','Impairment of Assets','ias-36-impairment-of-assets'],['IAS 37','Provisions, Contingent Liabilities and Contingent Assets','ias-37-provisions-contingent-liabilities-and-contingent-assets'],['IAS 38','Intangible Assets','ias-38-intangible-assets'],['IAS 40','Investment Property','ias-40-investment-property']];
views.std=function(){const ar=S.lang==='ar';
 return `<div class="card"><b>${ar?'المعايير الدولية للتقارير المالية (روابط رسمية)':'IFRS Accounting Standards (official links)'}</b>
 <p class="note">${ar?'لا يعرض هذا الموقع نص المعايير. اقرأ كل معيار من موقع IFRS Foundation الرسمي. حقوق النشر للمؤسسة، واستخدام نصوصها داخل المنتجات يحتاج ترخيصاً منها.':'This site does not reproduce the standards. Read each standard on the official IFRS Foundation site. The text is copyrighted by the Foundation and use inside products needs its licence.'}</p>
 <div class="scroll"><table><tr><th>${ar?'المعيار':'Standard'}</th><th>${ar?'الاسم الرسمي':'Official title'}</th><th>${ar?'المصدر':'Source'}</th></tr>${STD.map(([a,b,u])=>`<tr><td>${a}</td><td dir="ltr">${b}</td><td><a href="https://www.ifrs.org/issued-standards/list-of-standards/${u}/" target="_blank" rel="noopener">ifrs.org</a></td></tr>`).join('')}</table></div>
 <p class="note">${ar?'تحقق منه من ifrs.org: IFRS 18 يسري على الفترات السنوية التي تبدأ في 1 يناير 2027 أو بعده (مع السماح بالتطبيق المبكر) ويحل محل IAS 1. غير متحقق منه هنا: اعتماد أي معيار في بلدك (مصر والسعودية لهما معاييرهما وجهات اعتماد خاصة). راجع الجهة المحلية.':'Verified on ifrs.org: IFRS 18 applies to annual periods beginning on or after 1 January 2027 (earlier application permitted) and replaces IAS 1. Not verified here: whether a standard is adopted in your country (Egypt and Saudi Arabia have their own standards and adopting bodies). Check the local body.'}</p></div>`};

function exportAll(){const wb=XLSX.utils.book_new();const add=(n,a)=>XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(a),n);
 if(S.data){const d=S.data;add('Data',[[t('item'),...d.periods],...d.rows.map(r=>[r.label,...r.vals])]);
  add('Summary',[[t('item'),t('total'),t('avg'),t('growth')+' %'],...d.rows.map(r=>{const T=r.vals.reduce((a,b)=>a+b,0);return [r.label,T,Math.round(T/r.vals.length),r.vals[0]?+(((r.vals[r.vals.length-1]-r.vals[0])/Math.abs(r.vals[0]))*100).toFixed(1):'']})]);
  add('Forecast',[[t('item'),...Array.from({length:6},(_,i)=>'F'+(i+1))],...d.rows.map(r=>[r.label,...forecast(r.vals,'lin',6).map(Math.round)])])}
 if(S.tb){const c=tbCalc();add('TrialBalance',[[t('account'),t('acctype'),t('debit'),t('credit')],...S.tb.rows.map(r=>[r.label,t(r.type),r.d,r.c])]);
  add('Ratios',[[t('cr'),c.cr],[t('qr'),c.qr],[t('wc'),c.wc],[t('de'),c.de],[t('er')+' %',c.er],[t('gm')+' %',c.gm],[t('nm')+' %',c.nm],[t('roa')+' %',c.roa],[t('roe')+' %',c.roe]])}
 if(S.tb){const f=cfCalc();add('CashFlow',[['Item','Amount'],['Net income',f.ni],['Depreciation & amortization',f.dep],['Change in non-cash current assets',-f.dCA],['Change in current liabilities',f.dCL],['Operating cash flow',f.oper],['Investing cash flow',f.inv],['Financing cash flow',f.fin],['Net change in cash',f.net],['Opening cash',f.cash0],['Closing cash',f.cash1]])}
 if(!wb.SheetNames.length){alert(t('nodata'));return}XLSX.writeFile(wb,'finplan-analysis.xlsx')}
async function savePDF(){const btn=document.getElementById('pdfb');const old=btn.textContent;btn.textContent=t('pdfwait');
 try{const el=document.querySelector('main');const cv=await html2canvas(el,{scale:1.5,backgroundColor:'#f4f7f6'});const pdf=new jsPDF('p','mm','a4');const W=210,H=297,ih=cv.height*W/cv.width;const img=cv.toDataURL('image/jpeg',.92);let left=ih,pos=0;
  pdf.addImage(img,'JPEG',0,pos,W,ih);left-=H;while(left>0){pos-=H;pdf.addPage();pdf.addImage(img,'JPEG',0,pos,W,ih);left-=H}pdf.save('finplan-'+S.tab+'.pdf')}catch(e){alert(e.message)}btn.textContent=old}

function wire(){
 const $=id=>document.getElementById(id);
 const load=async f=>{try{const d=await readFile(f);if(!d){alert(S.lang==='ar'?'ما قدرت أقرأ جداول من الملف':'Could not read a table from this file');return null}return d}catch(e){alert(e.message);return null}};
 if(S.tab==='data'){$('drop').onclick=()=>$('file').click();$('file').onchange=async e=>{const d=await load(e.target.files[0]);if(d){S.data=d;S.item='__all';render()}};
  $('drop').ondragover=e=>e.preventDefault();$('drop').ondrop=async e=>{e.preventDefault();const d=await load(e.dataTransfer.files[0]);if(d){S.data=d;render()}};$('smp').onclick=()=>{S.data=sample();render()}}
 if(S.data&&$('item'))$('item').onchange=e=>{S.item=e.target.value;render()};
 if(S.tab==='dash'&&S.data){const v=series(S.item),p=S.data.periods;chart('c1',{type:'line',data:{labels:p,datasets:[{label:S.item==='__all'?t('total'):S.item,data:v,borderColor:'#14285a',tension:.3}]}});
  chart('c2',{type:'bar',data:{labels:S.data.rows.map(r=>r.label),datasets:[{label:t('total'),data:S.data.rows.map(r=>r.vals.reduce((a,c)=>a+c,0)),backgroundColor:'#14285a'}]}})}
 if(S.tab==='fc'&&S.data){const upd=()=>{const s=S.fs;s.method=$('fm').value;s.n=Math.max(1,+$('fn').value||6);s.scen=$('fs').value;const {v,f}=fcData(),p=S.data.periods;
   destroy();const lab=[...p,...f.map((_,i)=>'F'+(i+1))];chart('c1',{type:'line',data:{labels:lab,datasets:[{label:t('history'),data:[...v,...f.map(()=>null)],borderColor:'#14285a'},{label:t('forecast'),data:[...v.map((_,i)=>i==v.length-1?v[i]:null),...f],borderColor:'#d4a72c',borderDash:[6,4]}]}});
   $('ft').innerHTML=`<table><tr><th></th>${f.map((_,i)=>`<th>F${i+1}</th>`).join('')}<th>${t('total')}</th></tr><tr><td>${t('forecast')}</td>${f.map(x=>`<td>${fmt(x)}</td>`).join('')}<td><b>${fmt(f.reduce((a,c)=>a+c,0))}</b></td></tr></table>`};
  ['fm','fn','fs'].forEach(i=>$(i).onchange=upd);upd();$('fx').onclick=()=>{const {v,f}=fcData();exportXlsx([['',...S.data.periods,...f.map((_,i)=>'F'+(i+1))],[S.item,...v,...f.map(x=>Math.round(x))]],'forecast')}}
 if(S.tab==='bud'&&S.data){const rd=()=>{const s=S.bs;s.method=$('bm').value;s.g=+$('bg').value||0;s.n=+$('bn').value||3;s.h=Math.max(1,+$('bh').value||12)};
  $('bgen').onclick=()=>{rd();genBudget();$('bt').innerHTML=budTable()};
  $('bx').onclick=()=>{if(!S.genBudget){rd();genBudget()}const b=S.genBudget;exportXlsx([[t('item'),...b.periods],...b.rows.map(r=>[r.label,...r.vals])],'budget')}}
 if(S.tab==='var'&&S.data){$('bfile').onchange=async e=>{const d=await load(e.target.files[0]);if(d){S.budget=d;render()}};if($('usegen'))$('usegen').onclick=()=>{S.budget=S.genBudget;render()};varChart()}
}
function render(){destroy();const L=S.lang;document.documentElement.dir=T[L].dir;document.documentElement.lang=L;document.title=t('title');
 document.getElementById('app').innerHTML=`<header><h1>${S.lang==='ar'?'النخبة بلان':'Elite Plan'}</h1><div class="row"><button class="btn" id="xf">${t('xf')}</button><button class="btn" id="xall">${t('xall')}</button><button class="btn" id="pdfb">${t('pdf')}</button><button class="btn" id="lg">${t('lang')}</button></div></header><nav>${['data','dash','fc','bud','var','tb','bs','fz','std'].map(k=>`<button class="${S.tab===k?'on':''}" data-t="${k}">${k==='fz'?fl('tab'):k==='std'?(S.lang==='ar'?'المعايير':'Standards'):t(k)}</button>`).join('')}</nav><main>${views[S.tab]()}</main>`;
 document.getElementById('xall').onclick=exportAll;document.getElementById('xf').onclick=exportFormulas;document.getElementById('pdfb').onclick=savePDF;document.getElementById('lg').onclick=()=>{S.lang=S.lang==='ar'?'en':'ar';render()};document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>{S.tab=b.dataset.t;render()});wire();wireExtra()}
render();
