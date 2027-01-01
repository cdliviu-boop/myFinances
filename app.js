
const MN=['Ian','Feb','Mar','Apr','Mai','Iun','Iul','Aug','Sep','Oct','Noi','Dec'];
const MEN=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const F=['salariu','bonus','casa','npcc','facturi','crypto','economii'];
const FL=['Net salary','Bonus','Mortgage','Installments','Bills','Investments','Savings'];
const blank=()=>MN.map(()=>Object.fromEntries(F.map(k=>[k,''])));
let S=null,DB=null,tab=0,Y=0,handle=null,stamp=0,rev=0,dirty=false,status='No Excel file open.';
function use(db){DB=db;for(const d of Object.values(db.years)){d.expenses??=[];for(const t of d.taxes)if(t.nume=='Car tax')t.nume='Motor vehicle tax'}const ys=Object.keys(db.years).map(Number),now=new Date().getFullYear();Y=ys.includes(now)?now:Math.max(...ys);S=db.years[Y]}
const save=()=>{rev++;dirty=true;writeExcel()};
window.addEventListener?.('beforeunload',e=>{if(dirty){e.preventDefault();e.returnValue=''}});
const n=v=>+v||0,f=v=>v.toLocaleString('en-GB',{maximumFractionDigits:2});
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const ron=p=>n(p.suma)*(p.mon=='EUR'?n(S.eur):p.mon=='USD'?n(S.usd):1);
const days=d=>Math.round((new Date(d+'T00:00')-new Date().setHours(0,0,0,0))/864e5);
const inp=(path,v,type='number')=>`<input type="${type}" step="any" data-p="${path}" value="${esc(v)}">`;
const sel=(path,v,list)=>{const o=v==null||list.includes(v)?list:[...list,v];return `<select data-p="${path}">${o.map(x=>`<option value="${esc(x)}"${x==v?' selected':''}>${esc({Neachitat:'Unpaid',Achitat:'Paid'}[x]||x)}</option>`).join('')}</select>`;};
const table=(h,rows)=>`<div class="wrap"><table><tr>${h.map(x=>`<th>${x}</th>`).join('')}</tr>${rows.map(r=>`<tr>${r.map(c=>`<td>${c}</td>`).join('')}</tr>`).join('')}</table></div>`;
const inc=m=>n(m.salariu)+n(m.bonus),out=m=>n(m.casa)+n(m.npcc)+n(m.facturi);
const rest=m=>n(m.salariu)+n(m.bonus)-out(m)-n(m.crypto)-n(m.economii);
const grip=(k,i)=>`<button class="grip" draggable="true" data-row="${k}.${i}" title="Drag to reorder, or use the arrow keys" aria-label="Move row ${i+1}">⠿</button>`;
function payoff(d){const b=n(d.sold),p=n(d.rata),r=n(d.dob)/1200;if(b<=0)return'Paid off';if(p<=0)return'No payment set';if(p<=b*r)return'Payment too low';
const m=Math.ceil(r?-Math.log(1-r*b/p)/Math.log(1+r):b/p);return m+(m==1?' month':' months')}
const worth=x=>ron({suma:x.value===''?x.cost:x.value,mon:x.mon}),paid=x=>ron({suma:x.cost,mon:x.mon});
function investments(){const tot=S.assets.reduce((t,x)=>t+worth(x),0),gain=tot-S.assets.reduce((t,x)=>t+paid(x),0);
return`<h2>Investments</h2>${table(['','Name','Type','Units','Platform / wallet','Currency','Amount paid','Current value','Profit / loss (RON)',''],S.assets.map((x,i)=>[grip('assets',i),inp(`assets.${i}.nume`,x.nume,'text'),sel(`assets.${i}.type`,x.type,ASSET_TYPES),inp(`assets.${i}.units`,x.units),inp(`assets.${i}.wallet`,x.wallet,'text'),sel(`assets.${i}.mon`,x.mon,['RON','EUR','USD']),inp(`assets.${i}.cost`,x.cost),inp(`assets.${i}.value`,x.value),x.value===''?'–':f(worth(x)-paid(x)),`<button data-del="assets.${i}">Delete</button>`]))}<button data-add="assets">Add investment</button>${tot?`<p>Total investments: <strong>${f(tot)} RON</strong>${gain?` (profit / loss ${f(gain)} RON)`:''}</p>`:''}<small>Enter the current value by hand. If it is empty, the amount paid is used.</small>`}
// expense type -> Monthly column

const lines=(i,k)=>S.expenses.filter(e=>e.month==MEN[i]&&KIND[e.type]==k&&e.val!=='');
const months=()=>S.months.map((m,i)=>{const o={...m};for(const k of new Set(Object.values(KIND))){const l=lines(i,k);if(l.length)o[k]=Math.round(l.reduce((t,e)=>t+n(e.val),0)*100)/100}return o});

const pensionTotal=()=>(S.pension||[]).reduce((t,p)=>t+n(p.amount),0);
// spending per month and type: Expenses lines, plus amounts typed directly in Monthly
function expenseChart(){const data=MEN.map((x,i)=>{const o={};for(const e of S.expenses)if(e.month==x&&KIND[e.type]!='crypto'&&n(e.val)>0)o[e.type]=(o[e.type]||0)+n(e.val);
for(const k of ['casa','npcc','facturi'])if(!lines(i,k).length&&n(S.months[i][k])>0){const l=FL[F.indexOf(k)];o[l]=(o[l]||0)+n(S.months[i][k])}return o});
const types=[...new Set(data.flatMap(Object.keys))],sum=o=>Object.values(o).reduce((a,v)=>a+v,0),max=Math.max(1,...data.map(sum)),col=i=>['#f81f6b','#f9a27c','#b5179e','#ff6b8a','#ffc15e','#7b2cbf','#d00036','#ffadc6'][i%8];
return`<div class="bars">${data.map((o,i)=>`<div class="m"><div class="stack" title="${MEN[i]}: ${f(sum(o))} RON">${types.map((t,j)=>o[t]?`<i title="${MEN[i]}, ${esc(t)}: ${f(o[t])} RON" style="height:${100*o[t]/max}%;background:${col(j)}"></i>`:'').join('')}</div><span>${MEN[i]}</span></div>`).join('')}</div>
<div class="legend">${types.map((t,j)=>`<span><u style="background:${col(j)}"></u>${esc(t)}: ${f(data.reduce((a,o)=>a+(o[t]||0),0))} RON</span>`).join('')||'<small>Add an expense to see the chart.</small>'}</div>`}
function taxTotals(){const sum=a=>a.reduce((t,x)=>t+n(x.val),0),all=sum(S.taxes),due=sum(S.taxes.filter(t=>t.status!='Achitat'));return all?`<p>Total taxes: <strong>${f(all)} RON</strong>${due?` (unpaid: ${f(due)} RON)`:''}</p>`:''}
const tip=t=>`<span class="tip" tabindex="0" aria-label="${t}">i</span><span class="bubble" aria-hidden="true">${t}</span>`;
const views={
Summary(){const M=months(),inv=S.assets.reduce((t,x)=>t+worth(x),0),pens=pensionTotal(),saved=S.plas.reduce((a,p)=>a+ron(p),0),
debt=S.debts.reduce((a,d)=>a+n(d.sold),0),ti=M.reduce((a,m)=>a+inc(m),0),to=M.reduce((a,m)=>a+out(m),0),sv=M.reduce((a,m)=>a+n(m.economii)+n(m.crypto),0);
const card=(cls,title,help,body)=>`<section class="card ${cls}"><h3>${title}</h3>${tip(help)}${body}</section>`,big=(v,u)=>`<p class="big">${v}<small>${u}</small></p>`;
const kpi=(t,v,u,h)=>card('k',t,h,big(v,u));
const bars=(items,empty)=>items.map((x,i)=>`<div class="hb"><em>${String(i+1).padStart(2,'0')}</em><div><span>${esc(x.l)}<b>${x.t}</b></span><i><u style="width:${x.q}%"></u></i></div></div>`).join('')||`<small>${empty}</small>`;
const savings=['RON','EUR','USD'].map(c=>({c,sum:S.plas.reduce((t,p)=>t+(p.mon==c?n(p.suma):0),0),v:S.plas.reduce((t,p)=>t+(p.mon==c?ron(p):0),0)})).filter(x=>x.sum).map(x=>({l:x.c,q:saved?100*x.v/saved:0,t:`${f(x.sum)} ${x.c}`}));
const debts=S.debts.filter(d=>n(d.sold)>0).map(d=>({l:[d.type,d.bank].filter(Boolean).join(', '),q:100*n(d.sold)/debt,t:f(n(d.sold))+' RON'}));
const tl=S.plas.filter(p=>p.scad&&days(p.scad)>=0&&days(p.scad)<=92).sort((a,b)=>a.scad.localeCompare(b.scad)).map(p=>({d:days(p.scad),p}));
// smooth lines for income and outgoings
const max=Math.max(1,...M.flatMap(m=>[inc(m),out(m)])),X=i=>25+i*50,Yv=v=>175-135*v/max;
const path=a=>a.map((v,i)=>i?`C${X(i)-25} ${Yv(a[i-1])} ${X(i)-25} ${Yv(v)} ${X(i)} ${Yv(v)}`:`M${X(0)} ${Yv(v)}`).join('');
const series=(a,cls)=>{const top=Math.max(...a),at=a.indexOf(top);return`<path class="ln ${cls}" d="${path(a)}"/>${a.map((v,i)=>`<circle class="pt ${cls}" cx="${X(i)}" cy="${Yv(v)}" r="4"><title>${MEN[i]}: ${f(v)} RON</title></circle>`).join('')}${top?`<g class="call ${cls}" transform="translate(${Math.min(555,Math.max(45,X(at)))} ${Yv(top)-32})"><rect x="-40" width="80" height="22" rx="6"/><text y="15">${f(top)}</text></g>`:''}`};
const line=`<svg class="chart" viewBox="0 0 600 200" role="img" aria-label="Monthly income and loans and bills">${[40,85,130,175].map(y=>`<path class="grid" d="M0 ${y}H600"/>`).join('')}${series(M.map(inc),'a')}${series(M.map(out),'b')}${MEN.map((m,i)=>`<text class="ax" x="${X(i)}" y="195">${m}</text>`).join('')}</svg><div class="legend"><span><u style="background:#f81f6b"></u>Income</span><span><u style="background:#f9a27c"></u>Loans and bills</span></div>`;
const smax=Math.max(1,...M.map(m=>n(m.economii)));
const cols=`<div class="cols">${M.map((m,i)=>`<div title="${MEN[i]}: ${f(n(m.economii))} RON"><i style="height:${100*n(m.economii)/smax}%"></i><span>${MEN[i][0]}</span></div>`).join('')}</div>`;
// where the money is: holdings by type, plus investments and pension funds
const by={};for(const p of S.plas)by[p.type]=(by[p.type]||0)+ron(p);by.Investments=inv;by['Pension fund']=pens;
const parts=Object.entries(by).filter(x=>x[1]>0).sort((a,b)=>b[1]-a[1]),all=parts.reduce((t,x)=>t+x[1],0),hue=['#f5b800','#ff8a1f','#6a0dff','#f81f6b','#00a6a6','#3b82f6'];
const INFO={'Deposit':'Money locked for a fixed term','Government bonds':'Lent to the state until maturity','Cash':'Available right away','Savings account':'Flexible savings','Investments':'Crypto, stocks and funds','Pension fund':'P2 and P3 balances'};
const cards=parts.map(([l,v],i)=>{const q=100*v/all,pc=q<1?'<1':Math.round(q),count=l=='Investments'?S.assets.length:l=='Pension fund'?S.pension.length:S.plas.filter(p=>p.type==l).length;
return`<section class="res" style="--h:${hue[i%6]}"><div><h3>${esc(l)}</h3><p>${INFO[l]||''}</p><small><em>▼</em> ${count} ${count==1?'holding':'holdings'}</small></div><svg viewBox="0 0 80 80" role="img" aria-label="${esc(l)}: ${pc} percent of assets"><circle class="trk" cx="40" cy="40" r="33"/><circle class="arc" cx="40" cy="40" r="33" pathLength="100" stroke-dasharray="${q} ${100-q}" transform="rotate(-90 40 40)"/><circle class="in" cx="40" cy="40" r="24"/><text x="40" y="45">${pc}%</text></svg><div class="val"><b>Value RON</b><span>${f(v)}</span></div><span class="tip" tabindex="0" aria-label="Share of all assets">?</span><span class="bubble" aria-hidden="true">Share of all assets: savings by type, investments and pension funds, converted to RON.</span></section>`});
// beside the chart: only these three; Cash and Savings account get no card
const pick=l=>cards[parts.findIndex(x=>x[0]==l)]||'',side=['Deposit','Government bonds','Pension fund'].map(pick).join(''),rest=pick('Investments');
return`<svg width="0" height="0" aria-hidden="true"><linearGradient id="pk" x1="0" x2="1"><stop stop-color="#f81f6b"/><stop offset="1" stop-color="#f9b08a"/></linearGradient></svg><div class="dash">
${kpi('Net worth',f(saved+inv+pens-debt),'RON','All savings, investments and pension funds converted to RON, minus remaining debt.')}
${kpi('Debt remaining',f(debt),debt?`RON · savings cover it ${(saved/debt).toFixed(1)} times`:'RON','Sum of the remaining debt of all loans.')}
${inv?kpi('Investments',f(inv),'RON','Current value of investments. The amount paid is used when no current value is set.'):''}
${pens?kpi('Pension Fund',f(pens),'RON','Sum of the P2 and P3 amounts.'):''}
<div class="top">${card('inc','Income vs loans and bills','Monthly income and monthly loans and bills. The labels mark the highest month of each.',line)}${side?`<div class="side">${side}</div>`:''}</div>
${rest?`<div class="results">${rest}</div>`:''}
${card('w2','Savings by currency','Bar length is each currency’s share of savings, converted to RON.',bars(savings,'No savings yet.'))}
${card('w2','Loans','Each loan’s share of the total remaining debt.',bars(debts,'No debts.'))}
${card('w2','Saved per month','The Savings column in Monthly.',big(f(sv),'RON saved and invested this year')+cols)}
${card('w2','Maturities','Holdings maturing within the next 92 days.',tl.map(({d,p})=>`<div class="mat"><span>${esc([p.type,p.inst].filter(Boolean).join(', '))}<small>${n(p.suma).toLocaleString('en-GB',{maximumFractionDigits:2})} ${p.mon}</small></span><b class="${d<=30?'soon':''}">${d?d+(d==1?' day':' days'):'Today'}</b></div>`).join('')||'<small>Nothing matures in the next 3 months.</small>')}
${card('w4','Expenses','Spending per month by type. Investments and pension contributions are left out.',big(f(to),'RON loans and bills this year')+expenseChart())}
</div>`},
Monthly(){const M=months(),tot=M.reduce((a,m)=>a+n(m.economii),0);return`${table(['Month',...FL,'Left over'],M.map((m,i)=>{const used=F.some(k=>m[k]!=='');return[MEN[i],...F.map(k=>lines(i,k).length?`<input readonly tabindex="-1" title="Total from Expenses" value="${m[k]}">`:inp(`months.${i}.${k}`,m[k])),used?f(rest(m)):'–']}))}<p>Total savings by monthly: <strong>${f(tot)} RON</strong></p><small>Savings are not added to the Savings section automatically. Please transfer them there manually. Blue values are totals from Expenses.</small>`},
Savings(){return`<div class="row"><div>EUR rate ${inp('eur',S.eur)}</div><div>USD rate ${inp('usd',S.usd)}</div></div><h2>Savings and government bonds</h2>
${table(['','Type','Institution','Amount','Currency','Interest %','Maturity',''],S.plas.map((p,i)=>[grip('plas',i),sel(`plas.${i}.type`,p.type,SAVINGS_TYPES),sel(`plas.${i}.inst`,p.inst,['',...INST]),inp(`plas.${i}.suma`,p.suma),sel(`plas.${i}.mon`,p.mon,['RON','EUR','USD']),inp(`plas.${i}.dob`,p.dob),inp(`plas.${i}.scad`,p.scad,'date'),`<button data-del="plas.${i}">Delete</button>`]))}<div class="row totals"><button data-add="plas">Add holding</button>${['RON','EUR','USD'].filter(c=>S.plas.reduce((t,p)=>t+(p.mon==c?n(p.suma):0),0)).map(c=>`<div>Total ${c} <input readonly tabindex="-1" value="${S.plas.filter(p=>p.mon==c).reduce((t,p)=>t+n(p.suma),0).toLocaleString('en-GB',{maximumFractionDigits:2})}"></div>`).join('')}${n(S.eur)&&S.plas.some(p=>(p.mon=='EUR'||p.mon=='RON')&&n(p.suma))?`<div title="EUR total plus RON total divided by the EUR rate">Total in EUR <input readonly tabindex="-1" value="${n(S.eur)?S.plas.reduce((t,p)=>t+(p.mon=='EUR'?n(p.suma):p.mon=='RON'?n(p.suma)/n(S.eur):0),0).toLocaleString('en-GB',{maximumFractionDigits:2}):'–'}"></div>`:''}</div>
`},
Loans(){return`<h2>Loans</h2>${table(['','Type','Bank','Remaining debt','Monthly payment','Interest %','Due','Paid off in',''],S.debts.map((d,i)=>[grip('debts',i),sel(`debts.${i}.type`,d.type,LT),sel(`debts.${i}.bank`,d.bank,['',...BANKS]),inp(`debts.${i}.sold`,d.sold),inp(`debts.${i}.rata`,d.rata),inp(`debts.${i}.dob`,d.dob),inp(`debts.${i}.scad`,d.scad,'date'),payoff(d),`<button data-del="debts.${i}">Delete</button>`]))}<button data-add="debts">Add loan</button><p>Total remaining to pay: <strong>${f(S.debts.reduce((a,d)=>a+n(d.sold),0))} RON</strong></p>`},
Investments(){return`<div class="row"><div>EUR rate ${inp('eur',S.eur)}</div><div>USD rate ${inp('usd',S.usd)}</div></div>${investments()}`},
Expenses(){return`${table(['','Spending type','Month','Amount (RON)','Counts in','Comments',''],S.expenses.map((e,i)=>[grip('expenses',i),sel(`expenses.${i}.type`,e.type,Object.keys(KIND)),sel(`expenses.${i}.month`,e.month,MEN),inp(`expenses.${i}.val`,e.val),FL[F.indexOf(KIND[e.type])]||'–',inp(`expenses.${i}.note`,e.note,'text'),`<button data-del="expenses.${i}">Delete</button>`]))}<button data-add="expenses">Add expense</button><p>Total expenses: <strong>${f(S.expenses.reduce((t,e)=>t+n(e.val),0))} RON</strong></p>`},
'Pension Fund'(){const t=pensionTotal();return`${table(['','Name','Amount (RON)','Comments',''],(S.pension||[]).map((p,i)=>[grip('pension',i),sel(`pension.${i}.name`,p.name,['P2','P3']),inp(`pension.${i}.amount`,p.amount),inp(`pension.${i}.note`,p.note,'text'),`<button data-del="pension.${i}">Delete</button>`]))}<button data-add="pension">Add pension fund</button>${t?`<p>Total pension funds: <strong>${f(t)} RON</strong></p>`:''}`},
Taxes(){return`${table(['','Source','Comments','Year','Amount','Due date','Status',''],S.taxes.map((t,i)=>[grip('taxes',i),sel(`taxes.${i}.nume`,t.nume,[...new Set(['',...TAXES,t.nume||''])]),inp(`taxes.${i}.note`,t.note,'text'),inp(`taxes.${i}.an`,t.an),inp(`taxes.${i}.val`,t.val),inp(`taxes.${i}.scad`,t.scad,'date'),sel(`taxes.${i}.status`,t.status,['Neachitat','Achitat']),`<button data-del="taxes.${i}">Delete</button>`]))}<button data-add="taxes">Add tax</button>${taxTotals()}`}};
const NEW={pension:{name:'P2',amount:'',note:''},expenses:{type:'Bills',val:'',note:''},assets:{nume:'',type:'Stock',units:'',wallet:'',mon:'USD',cost:0,value:''},plas:{suma:0,mon:'RON',dob:0,scad:'',type:'Deposit',inst:''},debts:{type:'Nevoi personale',bank:'',sold:0,rata:0,dob:0,scad:''},taxes:{nume:'',note:'',an:'',val:'',scad:'',status:'Neachitat'}};
const MENU=[['Dashboard',[['Summary','--in']]],['Assets & Liabilities',[['Savings','--save'],['Loans','--out'],['Investments','--acc'],['Pension Fund','--save']]],['Income & Outcome',[['Monthly','--save'],['Expenses','--out']]],['Tax obligations',[['Taxes','--in']]]];
const ICON={
'Pension Fund':'M8 14S2 10.5 2 6a3 3 0 016-1 3 3 0 016 1c0 4.500-6 8-6 8z',
Summary:'M2 2h5v5H2zM9 2h5v5H9zM2 9h5v5H2zM9 9h5v5H9z',
Savings:'M2 6l6-4 6 4zM4 7v5M8 7v5M12 7v5M2 14h12',
Loans:'M1.5 4h13v9h-13zM1.5 7h13M4 10.5h3',
Investments:'M2 13l4-5 3 3 5-7M10 4h4v4',
Expenses:'M3 2h10v12H3zM5.5 5.5h5M5.5 8h5M5.5 10.5h3',
Monthly:'M2 3.5h12v10H2zM2 6.5h12M5 2v3M11 2v3',
Taxes:'M3.5 1.5h9v13l-2-1.3-2.5 1.3-2.5-1.3-2 1.3zM6 10l4-4.5M6 6h.1M10 10h.1'};
const icon=x=>`<svg viewBox="0 0 16 16" aria-hidden="true"><path d="${ICON[x]}"/></svg>`;
const names=MENU.flatMap(g=>g[1].map(x=>x[0])),$=id=>document.getElementById(id);
const fit=el=>{if(el.readOnly)el.style.width=el.value.length+1+'ch';else if(el.type=='number'||el.type=='text')el.style.minWidth=Math.max(9,el.value.length+3)+'ch'};
document.addEventListener('input',e=>{if(e.target.matches('input'))fit(e.target)});
function draw(){queueMicrotask(()=>document.querySelectorAll('#app input').forEach(fit));$('addy').disabled=$('year').disabled=!DB;$('year').innerHTML=Object.keys(DB?.years||{}).map(y=>`<option${y==Y?' selected':''}>${y}</option>`).join('');$('st').textContent=status;$('title').textContent=names[tab];$('nav').innerHTML=MENU.map(([g,items])=>`<h3>${g}</h3>`+items.map(([x,col])=>`<button data-tab="${names.indexOf(x)}" class="${names.indexOf(x)==tab?'on':''}">${icon(x)}${x}</button>`).join('')).join('');$('app').innerHTML=DB?views[names[tab]]():`<p>Open your Excel file to see your data. The app keeps none of it.</p>`}
document.addEventListener('change',e=>{const p=e.target.dataset.p;if(!p)return;const k=p.split('.'),last=k.pop();k.reduce((o,x)=>o[x],S)[last]=e.target.value;save();setTimeout(()=>{const a=document.activeElement?.dataset.p;draw();if(a)document.querySelector(`[data-p="${a}"]`)?.focus()})});
document.addEventListener('click',e=>{const d=e.target.dataset;if(d.tab)tab=+d.tab;else if(d.add){S[d.add].push({...NEW[d.add],...(d.add=='taxes'?{an:Y}:{}),...(d.add=='expenses'?{month:S.expenses.at(-1)?.month||MEN[Y==new Date().getFullYear()?new Date().getMonth():0]}:{})});save()}else if(d.del){if(!confirm('Delete this row?'))return;const[k,i]=d.del.split('.');S[k].splice(i,1);save()}else return;draw()});
$('year').onchange=e=>{Y=+e.target.value;S=DB.years[Y];e.target.blur();draw();enter()};
$('addy').onclick=()=>{const last=Math.max(...Object.keys(DB.years).map(Number)),next=last+1;if(!confirm(`Create ${next}? Balances and unpaid taxes are copied from ${last}.`))return;const d=structuredClone(DB.years[last]);
d.fond+=0;d.fond=n(d.fond)+d.months.reduce((a,m)=>a+n(m.economii),0);d.months=blank();d.expenses=[];d.taxes=d.taxes.filter(t=>t.status!='Achitat');DB.years[next]=d;Y=next;S=d;save();draw()};
// Excel storage
const COLS={months:['luna',...F],pension:['name','amount','note'],plas:['type','inst','suma','mon','dob','scad','nume'],debts:['type','bank','sold','rata','dob','scad'],assets:['nume','type','units','wallet','mon','cost','value'],taxes:['nume','an','val','scad','status','note'],expenses:['type','month','val','note']};
const SEC={pension:'Pension',months:'Monthly',plas:'Savings',debts:'Loans',assets:'Investments',taxes:'Taxes',expenses:'Expenses'},num=v=>v===''||v==null||isNaN(v)?v:+v;
function toBook(){const wb=new ExcelJS.Workbook();for(const[y,d]of Object.entries(DB.years)){const ws=wb.addWorksheet(y),title=t=>ws.addRow(['## '+t]).font={bold:true,size:13},head=h=>ws.addRow(h).font={bold:true};
title('Settings');['eur','usd','fond'].forEach(k=>ws.addRow([k,num(d[k])]));
for(const k in SEC){ws.addRow([]);title(SEC[k]);head(COLS[k]);d[k].forEach((o,i)=>ws.addRow(COLS[k].map(c=>num(c=='luna'?MN[i]:o[c]))))}
for(let i=1;i<=9;i++)ws.getColumn(i).width=18}return wb}
const val=c=>{let v=c.value;if(v&&typeof v=='object'){if(v instanceof Date)return v.toISOString().slice(0,10);v=v.result??v.richText?.map(t=>t.text).join('')??''}return v??''};
function fromBook(wb){const years={};for(const ws of wb.worksheets){if(!/^\d{4}$/.test(ws.name))continue;const d={fond:0,eur:0,usd:0,months:blank(),plas:[],debts:[],assets:[],taxes:[],expenses:[],pension:[],pension:[]};let sec='',h=null;
ws.eachRow(r=>{const a=String(val(r.getCell(1)));if(a.startsWith('## ')){sec=a.slice(3);h=null;return}
if(sec=='Settings'){d[a]=val(r.getCell(2));return}const k=Object.keys(SEC).find(x=>SEC[x]==sec);if(!k)return;
if(!h){h=[];r.eachCell((c,i)=>h[i]=val(c));return}
const o=Object.fromEntries(h.map((x,i)=>[x,val(r.getCell(i))]).filter(x=>x));
if(k=='months'){const i=MN.indexOf(o.luna);if(i>=0)F.forEach(x=>d.months[i][x]=o[x]??'')}else d[k].push(o)});years[ws.name]=d}
if(Object.keys(years).length)return{db:{years}};
throw Error('this is not a finances database')}
let queue=Promise.resolve();
function say(t){status=t;$('st').textContent=t}
function writeExcel(){if(!handle)return say('Changes are not saved yet. Click “New Excel file”.');const h=handle,r=rev;say('Saving…');queue=queue.then(async()=>{try{
if((await h.getFile()).lastModified!==stamp)return say('NOT SAVED: the file changed outside the app. Open it again.');
const buf=await toBook().xlsx.writeBuffer(),w=await h.createWritable();await w.write(buf);await w.close();stamp=(await h.getFile()).lastModified;if(r==rev)dirty=false;say('Saved to '+h.name)}
catch(e){say('NOT SAVED: close the file in Excel, then edit a field again.')}})}
async function read(file){const wb=new ExcelJS.Workbook();await wb.xlsx.load(await file.arrayBuffer());return fromBook(wb)}
const fail=e=>{if(e.name!='AbortError')alert('Could not open the file: '+e.message)},types=[{description:'Excel',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}];
const leave=()=>!dirty||confirm('Unsaved changes will be lost. Continue?');
$('xopen').onclick=async()=>{if(!leave())return;if(!window.showOpenFilePicker)return $('xfile').click();try{await queue;const[h]=await showOpenFilePicker({types});const file=await h.getFile(),r=await read(file);
if(await h.requestPermission({mode:'readwrite'})!='granted')throw Error('no write permission');use(r.db);handle=h;stamp=file.lastModified;dirty=false;status='Connected to '+h.name;draw()}catch(e){fail(e)}};
$('xfile').onchange=async e=>{try{const r=await read(e.target.files[0]);use(r.db);dirty=false;status='Imported. This browser cannot auto-save.';draw()}catch(x){fail(x)}e.target.value=''};
$('xnew').onclick=async()=>{try{let h=null;if(window.showSaveFilePicker)h=await showSaveFilePicker({suggestedName:'finances_db.xlsx',types});
if(!DB){use({years:{[Math.max(2027,new Date().getFullYear())]:{fond:0,eur:0,usd:0,months:blank(),plas:[],debts:[],assets:[],taxes:[]}}})}
if(h){handle=h;stamp=(await h.getFile()).lastModified;rev++;dirty=true;writeExcel()}else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([await toBook().xlsx.writeBuffer()]));a.download='finances_db.xlsx';a.click();dirty=false}draw()}catch(e){fail(e)}};
// row reordering
let drag=null;
const target=e=>{const g=e.target.closest?.('tr')?.querySelector('[data-row]');if(!g||!drag)return null;const[k,i]=g.dataset.row.split('.');return k==drag.k?{k,i:+i,tr:g.closest('tr')}:null};
const clear=()=>document.querySelectorAll('.above,.below').forEach(r=>r.classList.remove('above','below'));
function move(k,from,to){if(!DB)return;if(to<0||to>=S[k].length||from==to)return;S[k].splice(to,0,...S[k].splice(from,1));save();draw();document.querySelector(`[data-row="${k}.${to}"]`)?.focus()}
document.addEventListener('dragstart',e=>{const r=e.target.dataset?.row;if(!r)return;const[k,i]=r.split('.');drag={k,i:+i};e.dataTransfer.effectAllowed='move';e.dataTransfer.setData('text/plain',r);e.dataTransfer.setDragImage(e.target.closest('tr'),10,10)});
document.addEventListener('dragover',e=>{const t=target(e);clear();if(!t)return;e.preventDefault();if(t.i!=drag.i)t.tr.classList.add(t.i<drag.i?'above':'below')});
document.addEventListener('drop',e=>{const t=target(e);if(!t)return;e.preventDefault();const from=drag.i;drag=null;clear();move(t.k,from,t.i)});
document.addEventListener('dragend',()=>{drag=null;clear()});
document.addEventListener('keydown',e=>{const r=e.target.dataset?.row,step={ArrowUp:-1,ArrowDown:1}[e.key];if(!r||!step)return;e.preventDefault();const[k,i]=r.split('.');move(k,+i,+i+step)});
draw();
const th=document.getElementById('theme');th.checked=document.documentElement?.dataset.theme=='dark';
th.onchange=()=>{const t=th.checked?'dark':'light';document.documentElement.dataset.theme=t;try{localStorage.setItem('finances-theme',t)}catch(e){}};
th.addEventListener?.('change',()=>th.classList.add('go'));
let enterTimer;const enter=()=>{const m=document.getElementById('app');if(!m.classList)return;clearTimeout(enterTimer);m.classList.remove('enter');void m.offsetWidth;m.classList.add('enter');enterTimer=setTimeout(()=>m.classList.remove('enter'),900)};
document.addEventListener('click',e=>{if(e.target.dataset?.tab)enter()});enter();
