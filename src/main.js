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
tb:'ميزان المراجعة',bs:'القوائم والنسب',pdf:'تحميل PDF',xall:'تصدير مصنف التحليل',account:'الحساب',debit:'مدين',credit:'دائن',acctype:'التصنيف',
balanced:'الميزان متوازن',notbal:'الميزان غير متوازن',tbhint:'الصف: اسم الحساب ثم عمود المدين ثم عمود الدائن (أو عمود رصيد واحد، الموجب مدين والسالب دائن). التصنيف يُخمّن تلقائياً ويمكنك تعديله.',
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
tb:'Trial balance',bs:'Statements & ratios',pdf:'Download PDF',xall:'Export analysis workbook',account:'Account',debit:'Debit',credit:'Credit',acctype:'Class',
balanced:'Trial balance is balanced',notbal:'Trial balance is NOT balanced',tbhint:'Each row: account name, then Debit column, then Credit column (or one balance column: positive = debit, negative = credit). Classes are guessed automatically and you can change them.',
tbfile:'Upload trial balance',tbsample:'Sample trial balance',ca:'Current assets',nca:'Fixed assets',cl:'Current liabilities',ncl:'Long-term liabilities',eq:'Equity',rev:'Revenue',cogs:'Cost of sales',opx:'Expenses',
assets:'Total assets',liabs:'Total liabilities',equity:'Equity',ni:'Net income',gp:'Gross profit',wc:'Working capital',cr:'Current ratio',qr:'Quick ratio',de:'Debt to equity',er:'Equity ratio',gm:'Gross margin',nm:'Net margin',roa:'Return on assets',roe:'Return on equity',
is:'Income statement',bsheet:'Balance sheet',notb:'Upload a trial balance in the Trial balance tab first.',check:'Check: Assets = Liabilities + Equity + Net income',
topitems:'Top items',share:'Share by item',stack:'Items by period',pdfwait:'Building PDF...',libs:'Free libraries: Chart.js, SheetJS, pdf.js, jsPDF, html2canvas'}};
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
 chart('c1',{type:'bar',data:{labels:rows.map(r=>r.label),datasets:[{label:t('actual'),data:rows.map(r=>r.vals.slice(0,L).reduce((a,c)=>a+c,0)),backgroundColor:'#0f5c4d'},{label:t('budget'),data:rows.map(r=>b.rows.find(x=>x.label===r.label).vals.slice(0,L).reduce((a,c)=>a+c,0)),backgroundColor:'#e0a526'}]}})}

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
const f2=n=>isFinite(n)?Number(n).toLocaleString('en-US',{maximumFractionDigits:2}):'-';
views.tb=function(){const tb=S.tb;
 return `<div class="card"><div class="row"><label>${t('tbfile')}<input type="file" id="tbf" accept=".xlsx,.xls,.csv,.pdf"></label><button class="btn" id="tbs">${t('tbsample')}</button></div><p class="note">${t('tbhint')}</p></div>`+
 (tb?(()=>{const c=tbCalc();const ok=Math.abs(c.td-c.tc)<0.5;
  return `<div class="kpis"><div class="kpi">${t('debit')}<b>${fmt(c.td)}</b></div><div class="kpi">${t('credit')}<b>${fmt(c.tc)}</b></div><div class="kpi ${ok?'pos':'neg'}">${ok?t('balanced'):t('notbal')}<b>${fmt(c.td-c.tc)}</b></div></div>
  <div class="card scroll"><table id="tbt"><tr><th>${t('account')}</th><th>${t('acctype')}</th><th>${t('debit')}</th><th>${t('credit')}</th></tr>${tb.rows.map((r,i)=>`<tr><td>${r.label}</td><td><select data-i="${i}" class="tys">${TY.map(k=>`<option value="${k}" ${r.type===k?'selected':''}>${t(k)}</option>`).join('')}</select></td><td>${fmt(r.d)}</td><td>${fmt(r.c)}</td></tr>`).join('')}<tr><th>${t('total')}</th><th></th><th>${fmt(c.td)}</th><th>${fmt(c.tc)}</th></tr></table></div>
  <div class="card"><canvas id="c1"></canvas></div><div class="row"><button class="btn pri" id="tbx">${t('opx')}</button></div>`})():'')};
views.bs=function(){if(!S.tb)return `<div class="card">${t('notb')}</div>`;const c=tbCalc();const ok=Math.abs(c.chk)<0.5;
 const kp=(k,v,pct)=>`<div class="kpi">${t(k)}<b>${pct?f2(v)+'%':f2(v)}</b></div>`;
 return `<div class="kpis">${kp('cr',c.cr)}${kp('qr',c.qr)}${kp('wc',c.wc)}${kp('de',c.de)}${kp('er',c.er,1)}${kp('gm',c.gm,1)}${kp('nm',c.nm,1)}${kp('roa',c.roa,1)}${kp('roe',c.roe,1)}</div>
 <div class="card scroll"><b>${t('is')}</b><table><tr><td>${t('rev')}</td><td>${fmt(c.rev)}</td></tr><tr><td>${t('cogs')}</td><td>${fmt(c.cogs)}</td></tr><tr><th>${t('gp')}</th><th>${fmt(c.gp)}</th></tr><tr><td>${t('opx')}</td><td>${fmt(c.opx)}</td></tr><tr><th>${t('ni')}</th><th>${fmt(c.ni)}</th></tr></table></div>
 <div class="card scroll"><b>${t('bsheet')}</b><table><tr><td>${t('ca')}</td><td>${fmt(c.ca)}</td></tr><tr><td>${t('nca')}</td><td>${fmt(c.nca)}</td></tr><tr><th>${t('assets')}</th><th>${fmt(c.assets)}</th></tr>
 <tr><td>${t('cl')}</td><td>${fmt(c.cl)}</td></tr><tr><td>${t('ncl')}</td><td>${fmt(c.ncl)}</td></tr><tr><th>${t('liabs')}</th><th>${fmt(c.liabs)}</th></tr><tr><td>${t('eq')}</td><td>${fmt(c.eq)}</td></tr><tr><td>${t('ni')}</td><td>${fmt(c.ni)}</td></tr><tr><th>${t('equity')}</th><th>${fmt(c.equityTotal)}</th></tr></table>
 <p class="note ${ok?'fav':'unf'}">${t('check')}: ${fmt(c.chk)}</p></div>
 <div class="card"><canvas id="c1"></canvas></div><div class="card"><canvas id="c2"></canvas></div><div class="row"><button class="btn pri" id="bsx">${t('opx')}</button></div>`};
const PAL=['#0f5c4d','#e0a526','#3b6ea5','#b3261e','#7a4fa3','#2e9e6f','#d9772b','#5b6b67','#1b7f3b','#a0522d'];
function wireExtra(){const $=id=>document.getElementById(id);
 if(S.tab==='fz'){document.querySelectorAll('.fzi').forEach(i=>i.oninput=e=>{S.fz[e.target.dataset.k]=e.target.value;fzRender()});$('fzt').onchange=e=>{S.fz.type=e.target.value;Object.assign(S.fz,ACT[e.target.value].p,{tgt:Math.round(ACT[e.target.value].p.cap*0.6)});render()};fzRender()}
 if(S.tab==='tb'){$('tbs').onclick=()=>{S.tb=sampleTB();render()};$('tbf').onchange=async e=>{try{const f=e.target.files[0];let grid;if(/\.pdf$/i.test(f.name)){const d=await parsePDF(await f.arrayBuffer());grid=d?d.rows.map(r=>[r.label,...r.vals]):null}else{const wb=XLSX.read(await f.arrayBuffer());grid=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:''})}
   const tb=grid&&tbFromGrid(grid);if(!tb){alert(S.lang==='ar'?'ما قدرت أقرأ ميزان من الملف':'Could not read a trial balance from this file');return}S.tb=tb;render()}catch(er){alert(er.message)}};
  if(S.tb){document.querySelectorAll('.tys').forEach(sel=>sel.onchange=e=>{S.tb.rows[+e.target.dataset.i].type=e.target.value;render()});
   const by={};TY.forEach(k=>by[k]={d:0,c:0});S.tb.rows.forEach(r=>{by[r.type].d+=r.d;by[r.type].c+=r.c});
   chart('c1',{type:'bar',data:{labels:TY.map(t),datasets:[{label:t('debit'),data:TY.map(k=>by[k].d),backgroundColor:'#0f5c4d'},{label:t('credit'),data:TY.map(k=>by[k].c),backgroundColor:'#e0a526'}]}});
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
 chart('c1',{type:'bar',data:{labels:c.yrs.map(y=>fl('yr')+' '+y.y),datasets:[{label:fl('np'),data:c.yrs.map(y=>Math.round(y.np)),backgroundColor:'#0f5c4d'},{type:'line',label:fl('cum'),data:c.yrs.map(y=>Math.round(y.cum)),borderColor:'#e0a526'}]}});
 document.getElementById('fzx').onclick=()=>{const zz=c.z;const L=['cap','hc','sal','rent','oth','price','vc','units','gr','inf','tax','disc','tgt'];exportXlsx([[fl('act'),zz.act],[fl('type'),ACT[zz.type][S.lang]],...L.map(k=>[fl(k),+zz[k]]),[],[fl('p1'),c.yrs[0].np],[fl('p5'),c.yrs.reduce((a,y)=>a+y.np,0)],[fl('beu'),c.beu],[fl('ber'),c.ber],[fl('bem'),c.bem],[fl('roi'),c.roi],[fl('npv'),c.npv],[fl('irr'),c.irr],[fl('tp'),c.tp],[],[fl('yr'),1,2,3,4,5],...[['u','u'],['rev','rev'],['vcost','vcst'],['fcost','fc'],['np','np'],['cum','cum']].map(([l,k])=>[fl(l),...c.yrs.map(y=>Math.round(y[k]))])],'feasibility')}}
function exportAll(){const wb=XLSX.utils.book_new();const add=(n,a)=>XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(a),n);
 if(S.data){const d=S.data;add('Data',[[t('item'),...d.periods],...d.rows.map(r=>[r.label,...r.vals])]);
  add('Summary',[[t('item'),t('total'),t('avg'),t('growth')+' %'],...d.rows.map(r=>{const T=r.vals.reduce((a,b)=>a+b,0);return [r.label,T,Math.round(T/r.vals.length),r.vals[0]?+(((r.vals[r.vals.length-1]-r.vals[0])/Math.abs(r.vals[0]))*100).toFixed(1):'']})]);
  add('Forecast',[[t('item'),...Array.from({length:6},(_,i)=>'F'+(i+1))],...d.rows.map(r=>[r.label,...forecast(r.vals,'lin',6).map(Math.round)])])}
 if(S.tb){const c=tbCalc();add('TrialBalance',[[t('account'),t('acctype'),t('debit'),t('credit')],...S.tb.rows.map(r=>[r.label,t(r.type),r.d,r.c])]);
  add('Ratios',[[t('cr'),c.cr],[t('qr'),c.qr],[t('wc'),c.wc],[t('de'),c.de],[t('er')+' %',c.er],[t('gm')+' %',c.gm],[t('nm')+' %',c.nm],[t('roa')+' %',c.roa],[t('roe')+' %',c.roe]])}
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
 document.getElementById('app').innerHTML=`<header><h1>${S.lang==='ar'?'النخبة بلان':'Elite Plan'}</h1><div class="row"><button class="btn" id="xall">${t('xall')}</button><button class="btn" id="pdfb">${t('pdf')}</button><button class="btn" id="lg">${t('lang')}</button></div></header><nav>${['data','dash','fc','bud','var','tb','bs','fz'].map(k=>`<button class="${S.tab===k?'on':''}" data-t="${k}">${k==='fz'?fl('tab'):t(k)}</button>`).join('')}</nav><main>${views[S.tab]()}</main>`;
 document.getElementById('xall').onclick=exportAll;document.getElementById('pdfb').onclick=savePDF;document.getElementById('lg').onclick=()=>{S.lang=S.lang==='ar'?'en':'ar';render()};document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>{S.tab=b.dataset.t;render()});wire();wireExtra()}
render();
