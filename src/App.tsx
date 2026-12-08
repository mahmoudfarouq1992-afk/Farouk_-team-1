import React, { useEffect, useRef } from 'react';
import { D2 } from './data2';
import { VIS as V } from './visits';
import { SVC } from './svc';
import { RC } from './rc';
import { CO } from './coach';
import { DA } from './daily';


function exportXls(){const m=document.getElementById('m');if(!m)return;const esc=(t:string)=>t.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
 let body='';const title=(document.querySelector('#nav button.on')?.textContent||'Dashboard').trim();
 m.querySelectorAll('.card').forEach((c:any)=>{const tb=c.querySelector('table');if(!tb)return;const h=c.querySelector('h2');let rows='';
  tb.querySelectorAll('tr').forEach((r:any)=>{if(r.style.display==='none')return;rows+='<tr>'+[...r.children].map((x:any)=>{const tag=x.tagName==='TH'?'th':'td';return `<${tag}>${esc(x.innerText.replace(/[\u2195\u25B2\u25BC\u2191\u2193]/g,'').trim())}</${tag}>`}).join('')+'</tr>'});
  body+=(h?`<h3>${esc(h.innerText.trim())}</h3>`:'')+`<table border="1">${rows}</table><br>`});
 if(!body){alert('No table in this tab to export.');return}
 const html=`<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="utf-8"></head><body><h2>Farouk team: ${esc(title)}</h2>${body}</body></html>`;
 const b=new Blob(['\ufeff'+html],{type:'application/vnd.ms-excel;charset=utf-8'});const a=document.createElement('a');const d=new Date();const p2=(x:number)=>String(x).padStart(2,'0');
 a.href=URL.createObjectURL(b);a.download=`Farouk-${title.replace(/[^A-Za-z0-9]+/g,'-')}-${d.getFullYear()}-${p2(d.getMonth()+1)}-${p2(d.getDate())}.xls`;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1000)}

export function App() {
    const root = useRef<HTMLDivElement>(null);
    useEffect(() => {
        const D = D2;
        const nav = root.current!.querySelector('#nav') as HTMLElement;
        const m = root.current!.querySelector('#m') as HTMLElement;
        let cur = 'sum', rep = '', pf = 'All', vt = 'ov', pt = 'AM', sv = 'Visits'; let ssc='', sdir=1; let day='', usrSel='', dtab='All';
        const f0=x=>x==null||x===''?'':Math.round(x).toLocaleString('en-US');const pc=x=>x==null||x===''?'':(x*100).toFixed(1)+'%';
const cl=x=>x==null?'':(x>=1?'g':(x<0.9?'r':''));
const reps:any[]=D.S.slice(4,10).map(r=>r[0]);
const tabs=[['sum','Summary'],['rep','Sales'],['perf','Performance'],['prod','Products'],['mon','Monthly'],['svc','Service'],['notes','Notes']];
const T='Farouk';rep=T;const allR=[T,...reps];
(function(){
 for(const k of ['AM','PM','PH']){const sm=V[k].sum,dl=V[k].daily;let tot=0,days=0,pw=0,pd=0,cw=0;const byd:any={};
  reps.forEach(r=>{const s=sm[r];if(!s)return;tot+=s.total;days+=s.days;if(s.prev!=null){pw+=s.prev*s.days;pd+=s.days;cw+=s.chg*s.days}});
  (dl as any)[T]=null;reps.forEach(r=>(dl[r]||[]).forEach((d:any)=>{byd[d[0]]=(byd[d[0]]||0)+d[1]}));
  dl[T]=Object.keys(byd).sort((a,b)=>parseInt(a.split(' ')[1])-parseInt(b.split(' ')[1])).map(d=>[d,byd[d]]);
  sm[T]={total:tot,days,avg:tot/days};if(pd){sm[T].prev=pw/pd;sm[T].chg=cw/pd}}
 for(const k of ['AM','PM']){const o:any={};reps.forEach(r=>{const pp=V.P[k][r];if(!pp)return;Object.keys(pp).forEach(x=>{o[x]=(o[x]||0)+pp[x]})});V.P[k][T]=o}
 const mm:any={acc:0,over:0,under:0,unc:0,tot:0};reps.forEach(r=>{for(const x in mm)mm[x]+=V.M[r][x]});mm.pa=mm.acc/mm.tot;mm.pu=mm.unc/mm.tot;V.M[T]=mm;
})();
const TK='Mahmoud team';const mkey=(r:string)=>r==T?TK:r;
function sRow(r:string){if(r!=T)return D.S.find(x=>x[0]==r);const t=D.S.find(x=>String(x[0]).startsWith('Mahmoud team')).slice();t[0]=T;t[10]=V.AM.sum[T].avg;t[11]=V.PM.sum[T].avg;t[12]=V.PH.sum[T].avg;t[13]=V.M[T].pa;t[14]=V.M[T].pu;return t}
function pRows(r:string){if(r!=T)return D.P.slice(2).filter(x=>x[0]==r);const g:any={};D.P.slice(2).forEach(x=>{if(!reps.includes(x[0]))return;const a=g[x[1]]||(g[x[1]]=[T,x[1],0,0,0,0,0,0,0,0]);[2,3,5,6,8,9].forEach(j=>a[j]+=x[j]||0)});return Object.values(g).map((a:any)=>{a[4]=a[3]?a[2]/a[3]:0;a[7]=a[6]?a[5]/a[6]:0;return a})}

function totRow(r:string){const rows:any[]=pRows(r);const t:any[]=[r==T?'Total (team)':'Total','All products',0,0,0,0,0,0,0,0];[2,3,5,6,8,9].forEach(j=>{t[j]=rows.reduce((a:any,x:any)=>a+(Number(x[j])||0),0)});t[4]=t[3]?t[2]/t[3]:0;t[7]=t[6]?t[5]/t[6]:0;
 return '<tr class="b">'+t.map((v,j)=>j==0?`<td>${v}</td>`:j==1?'<td class="l">All products</td>':[4,7].includes(j)?`<td class="${cl(v)}">${pc(v)}</td>`:`<td>${f0(v)}</td>`).join('')+'</tr>'}
function go(t:any,r?:any){cur=t;if(r){rep=r;vt='ov'}draw()}
const VIS = V;
const vtBtns=()=>'';const vtBtnsOld=()=>'<div class="chips vt">'+[].map(([k,n])=>`<button class="${k==vt?'on':''}" data-vt="${k}">${n}</button>`).join('')+'</div>';
const f1=(x:any)=>x==null?'-':Number(x).toFixed(1);

function rkLocal(x:string){const u=String(x).toLowerCase();if(u.indexOf('adel')==0)return 'Adel Abdelazim';if(u.indexOf('ahmed saad')==0)return 'Ahmed Saad';if(u.indexOf('hesham')==0)return 'Hesham Hazem';if(u.indexOf('mounir')==0)return 'Mounir Borham';if(u.indexOf('tawf')==0)return 'Tawfeek George';if(u.indexOf('hamdy')==0)return 'Mohamed Hamdy';return ''}
function dayView(){const f0=(x:any)=>x==null?'n/a':Number(x).toLocaleString('en-US');
 const dates:any[]=DA.dates;const lt=(()=>{const n=new Date();const p2=(x:number)=>String(x).padStart(2,'0');return n.getFullYear()+'-'+p2(n.getMonth()+1)+'-'+p2(n.getDate())})();
 const d=day||((lt>=dates[0]&&lt<=dates[dates.length-1])?lt:(DA.today||dates[dates.length-1]));
 const usr=usrSel||DA.users[0];const tab=dtab||'All';
 const key=(s:string)=>String(s).toLowerCase().replace(/[^a-z]/g,'');
 const isFuture=d>lt, isToday=d==lt; const nw=new Date(); const cl2=new Date(d+'T12:00:00'); cl2.setDate(cl2.getDate()+1);
 const closed=!isNaN(cl2.getTime())&&nw>cl2;
 const pend=isFuture?'Not due yet':(closed?'Missed':(isToday?'Not recorded yet':'Not recorded in the data'));
 const pcls=isFuture?'':(closed?'r':'');
 const repOf:any=DA.umap[usr]||'(own)';
 const S:any=(DA.sum[d]||{})[usr];
 const P:any=((DA.pm[d]||{})[usr])||null; const A:any=((DA.am[d]||{})[usr])||null;
 const VR:any[]=((DA.vis[d]||{})[repOf])||[];
 const vk=new Set(VR.filter((x:any)=>x[0]=='PM').map((x:any)=>key(x[1])));
 const ak=new Set(VR.filter((x:any)=>x[0]=='AM').map((x:any)=>key(x[4]||x[1])));
 const dt=new Date(d+'T00:00:00'); const dlabel=isNaN(dt.getTime())?d:dt.toDateString();
 const coachList:string[]=(S&&S[3])?S[3]:[];
 let h=`<div class="card"><h2>Farouk: Daily</h2><div class="chips vt"><input id="daypick" type="date" value="${d}" min="${dates[0]}" max="${dates[dates.length-1]}" style="padding:6px 10px;border:1px solid #cfe0e2;border-radius:16px;font:inherit"><select id="userpick" style="padding:6px 10px;border:1px solid #cfe0e2;border-radius:16px;font:inherit">${DA.users.map((u:string)=>`<option value="${u}"${u==usr?' selected':''}>${u=='Mahmoud (supervisor)'?'Mahmoud (you)':u}</option>`).join('')}</select><button data-day="${DA.today}" class="${d==DA.today?'on':''}">Today</button>${['All','PM','AM','Coaching'].map(t=>`<button data-dtab="${t}" class="${t==tab?'on':''}">${t}</button>`).join('')}</div></div>`;
 h+=`<div class="card"><h2>CRM planner: ${usr=='Mahmoud (supervisor)'?'Mahmoud (you)':usr}, ${dlabel}</h2><div class="kp" style="margin-top:8px">`;
 if(!S){h+=`<div><b>not pulled</b><span>this date and user are not in the planner data</span></div></div><div class="note">This date and user are not in the planner data available to the page (not pulled or not yet supplied). They are shown as missing, not as zero.</div></div>`}
 else{const tot=S[0],hosp=S[1],docs=S[2];
  const visN=(tot===0)?0:(P?P.filter((x:any)=>vk.has(key(x[0]))).length:null);
  const amVis=(hosp===0)?0:(A?A.filter((x:any)=>ak.has(key(x[0]))).length:null);
  const pendN=visN==null?null:docs-visN;
  h+=`<div><b>${f0(tot)}</b><span>Total (PM plans)</span></div><div><b>${f0(hosp)}</b><span>Hospital (AM plans)</span></div><div><b>${f0(docs)}</b><span>Doctors (PM)</span></div><div><b>${S[3]===null?'n/a':coachList.length}</b><span>Coaching plans</span></div>`;
  h+=`<div><b>${visN==null?'n/a':f0(visN)}</b><span>Visited (PM)</span></div><div><b class="${visN==null?'':'p'}">${pendN==null?'n/a':f0(pendN)}</b><span>${pend}</span></div>`;
  h+=`</div><div class="note">Planner read ${DA.asofPlan}. Visited and ${pend.toLowerCase()} are matched against the reports pulled ${DA.asofVisits}${amVis!=null?'; AM workplaces visited: '+amVis:''}.${(P||tot===0)?'':' The PM doctor list for this date is not in the extract, so Visited is n/a.'}</div></div>`;
 }
 if(tab=='All'||tab=='PM'){h+=`<div class="card sc"><h2>PM doctor plans (${usr=='Mahmoud (supervisor)'?'you':usr})</h2>`;
  if(!S){h+='<div class="note">Not in the pulled data.</div></div>'}
  else if(S[0]===0){h+='<div class="note">No PM doctor plans for this user on this date.</div></div>'}
  else if(!P){h+=`<div class="note">The PM doctor list for this date is not in the extract${S[0]==null?'':'; only the count ('+S[0]+') is available'}.</div></div>`}
  else if(!P.length){h+='<div class="note">No PM doctor plans for this user on this date.</div></div>'}
  else{h+='<table><tr><th>Doctor</th><th>Speciality</th><th>Brick</th><th>Status</th></tr>'+P.map((x:any)=>{const hit=vk.has(key(x[0]));return `<tr><td class="l">${x[0]}</td><td class="l">${x[1]}</td><td class="l">${x[2]}</td><td class="${hit?'g':pcls}">${hit?'Visited':pend}</td></tr>`}).join('')+'</table></div>'}}
 if(tab=='All'||tab=='AM'){h+=`<div class="card sc"><h2>AM hospital plans (${usr=='Mahmoud (supervisor)'?'you':usr})</h2>`;
  if(!S){h+='<div class="note">Not in the pulled data.</div></div>'}
  else if(S[1]===0){h+='<div class="note">No AM hospital plans for this user on this date.</div></div>'}
  else if(!A){h+=`<div class="note">The AM workplace list for this date is not in the extract${S[1]==null?'':'; only the count ('+S[1]+') is available'}.</div></div>`}
  else if(!A.length){h+='<div class="note">No AM hospital or workplace plans for this user on this date.</div></div>'}
  else{h+='<table><tr><th>Workplace</th><th>Type</th><th>Status</th></tr>'+A.map((x:any)=>{const hit=ak.has(key(x[0]));return `<tr><td class="l">${x[0]}</td><td class="l">${x[1]}</td><td class="${hit?'g':pcls}">${hit?'Visited':pend}</td></tr>`}).join('')+'</table></div>'}}
 if(tab=='All'||tab=='Coaching'){h+=`<div class="card sc"><h2>Coaching plans (${usr=='Mahmoud (supervisor)'?'you':usr})</h2>`;
  if(!S){h+='<div class="note">Not in the pulled data.</div></div>'}
  else if(S[3]===null){h+='<div class="note">Not in the pulled data.</div></div>'}
  else if(!coachList.length){h+='<div class="note">No coaching plan on this date.</div></div>'}
  else{h+='<table><tr><th>Rep to coach</th><th>Visit recorded that day</th></tr>'+coachList.map((r:string)=>{const rp:any=Object.keys(DA.umap).find((k:string)=>DA.umap[k]===rkLocal(r));const vv:any[]=(rp?((DA.vis[d]||{})[DA.umap[rp]]||[]):[]).filter((x:any)=>x[3]);return `<tr><td class="l">${r}</td><td class="${vv.length?'g':pcls}">${vv.length?'yes ('+vv.length+')':pend}</td></tr>`}).join('')+'</table></div>'}}
 return h}
function rcm(r:string){const ar=(t:string)=>/[\u0600-\u06FF]/.test(t);const rs=r==T?reps:[r];let tot=0,dot=0,rv=0;const rows:any[]=[];rs.forEach((x:string)=>{const c=RC[x];if(!c)return;tot+=c.tot;dot+=c.dot;c.rows.forEach((z:any)=>{rv+=z.n;rows.push({...z,rep:x})})});if(r==T)rows.sort((a:any,b:any)=>b.n-a.n);
 return `<div class="card"><h2>${r}: repeated comments</h2><div class="kp" style="margin-top:8px"><div><b>${tot}</b><span>PM visits with a comment</span></div><div><b>${rv}</b><span>Visits with a repeated comment</span></div><div><b>${tot?(rv/tot*100).toFixed(0)+'%':''}</b><span>Share of commented visits</span></div><div><b>${rows.length}</b><span>Repeated comments</span></div><div><b>${dot}</b><span>Dot-only comments (not counted)</span></div></div></div><div class="card sc"><table><tr>${r==T?'<th>Rep</th>':''}<th>Comment</th><th>Times repeated</th><th>Doctors</th></tr>`+rows.map((z:any)=>`<tr>${r==T?`<td class="l">${z.rep}</td>`:''}<td class="l cm" dir="${ar(z.t)?'rtl':'ltr'}">${z.t}</td><td>${z.n}</td><td>${z.d}</td></tr>`).join('')+'</table></div>'}
function missed(r:string){const m=VIS.M[r];if(!m)return '';const p=(x:number)=>(x/m.tot*100).toFixed(1)+'%';
 const row=(n:string,v:number,d:string)=>`<tr><td class="w">${n}<div class="note">${d}</div></td><td>${v}</td><td>${p(v)}</td></tr>`;
 return `<div class="card"><h2>${r}: Missed (customers)</h2><div class="kp" style="margin-top:8px"><div><b>${(m.pa*100).toFixed(1)}%</b><span>Accomplished</span></div><div><b class="rt">${(m.pu*100).toFixed(1)}%</b><span>Uncovered</span></div><div><b>${m.tot}</b><span>Customers</span></div></div></div><div class="card sc"><table><tr><th>Status</th><th>Customers</th><th>% of total</th></tr>`
 +row('Accomplished',m.acc,'visits equal the plan')+row('Over',m.over,'visits above the plan (includes visited customers with plan 0)')+row('Under',m.under,'visits below the plan')+row('Uncovered',m.unc,'0 visits')
 +`<tr class="b"><td>Total</td><td>${m.tot}</td><td>100%</td></tr></table></div>`}
function calls(r:string){let o=`<div class="card"><h2>${r}: Calls per product</h2></div>`;
 for(const k of ['AM','PM']){const pp=VIS.P[k]&&VIS.P[k][r];if(!pp)continue;const tv=pp['Total calls (visits)'];
  o+=`<div class="card sc"><h2>${k}: ${tv} visits</h2><table><tr><th>Product</th><th>Calls</th><th>% of visits</th></tr>`+Object.keys(pp).filter(x=>x!='Total calls (visits)'&&x!='Total product calls').map(x=>`<tr><td>${x}</td><td>${pp[x]}</td><td>${tv?(pp[x]/tv*100).toFixed(0)+'%':''}</td></tr>`).join('')+`<tr class="b"><td>Total product calls</td><td>${pp['Total product calls']}</td><td></td></tr></table></div>`}
 return o}
function coach(){const f1=(x:number)=>x.toFixed(1);
 let o=`<div class="card"><h2>Farouk: Coach (PM visits with the reps)</h2><div class="kp" style="margin-top:8px"><div><b>${CO.tot}</b><span>PM visits as Coach</span></div><div><b>${CO.nd}</b><span>Days out with reps</span></div><div><b>${f1(CO.avg)}</b><span>Average visits per day out</span></div><div><b>${CO.reps.length}</b><span>Reps visited</span></div><div><b>${CO.own}</b><span>Visits under his own user (this cycle)</span></div></div></div>`;
 o+='<div class="card sc"><h2>By rep</h2><table><tr><th>Rep</th><th>Brick</th><th>Days</th><th>PM visits</th><th>Avg per day</th></tr>'+CO.reps.map((r:any)=>`<tr><td class="l">${r.rep}</td><td class="l">${r.brick}</td><td>${r.days}</td><td>${r.pm}</td><td>${f1(r.pm/r.days)}</td></tr>`).join('')+`<tr class="b"><td class="l">Total</td><td></td><td>${CO.nd}</td><td>${CO.pm}</td><td>${f1(CO.avg)}</td></tr></table></div>`;
 o+='<div class="card sc"><h2>Visits per day</h2><table><tr><th>Day</th><th>Rep</th><th>Bricks</th><th>PM visits</th></tr>'+CO.days.map((r:any)=>`<tr><td class="l">${r.d}</td><td class="l">${r.rep}</td><td class="l">${r.brick}</td><td>${r.pm}</td></tr>`).join('')+`<tr class="b"><td class="l">Total</td><td></td><td></td><td>${CO.pm}</td></tr></table></div>`;
 return o}
function perf(r:string,k:string){
 const sm=VIS[k].sum[r]||{},dl=VIS[k].daily[r]||[],lbl=k=='PH'?'Pharmacy visits':(k=='AM'?'AM visits (doctors)':'PM visits (doctors)');
 let o=`<div class="card"><h2>${r}: ${lbl}</h2><div class="kp" style="margin-top:8px"><div><b>${f1(sm.avg)}</b><span>${k=='PM'?'Call rate':'Visits per day'}</span></div><div><b>${sm.total??'-'}</b><span>Total visits</span></div><div><b>${sm.days??'-'}</b><span>Working days</span></div>`;
 if(k=='PM'){const PP:any={'Adel Abdelazim':361,'Ahmed Saad':385,'Hesham Hazem':379,'Mohamed Hamdy':360,'Mounir Borham':329,'Tawfeek George':341};const pt_=r=='Farouk'?Object.values(PP).reduce((a:any,b:any)=>a+b,0) as number:PP[r];if(pt_&&sm.days){const PD:any={'Adel Abdelazim':29,'Ahmed Saad':33,'Hesham Hazem':33,'Mohamed Hamdy':30,'Mounir Borham':29,'Tawfeek George':29};const pdays:number=r=='Farouk'?Object.values(PD).reduce((a:any,b:any)=>a+b,0) as number:PD[r];const pd_=pt_/pdays,gap=sm.avg-pd_;o+=`<div><b>${f1(pd_)}</b><span>Planned Avg</span></div><div><b class="${gap>=0?'gt':'rt'}">${gap>0?'+':''}${f1(gap)}</b><span>Call rate vs Planned Avg</span></div><div><b>${pt_}</b><span>Planned visits (full cycle, CRM)</span></div><div><b>${pdays}</b><span>Plan days (CRM, ${r=='Farouk'?'sum of the 6 reps':'his own working days'})</span></div>`;const PT6:any={'Adel Abdelazim':182,'Ahmed Saad':187,'Hesham Hazem':191,'Mohamed Hamdy':179,'Mounir Borham':146,'Tawfeek George':165};const pt6:number=r=='Farouk'?1050:PT6[r];if(pt6&&sm.total!=null){o+=`<div><b>${pt6}</b><span>PM planned through 7 Dec (CRM, 8 Dec)</span></div><div><b class="${sm.total>=pt6?'gt':'rt'}">${(sm.total/pt6*100).toFixed(1)}%</b><span>PM visit volume vs plan through 7 Dec</span></div>`;if(r=='Farouk')o+=`<div><b>1,105</b><span>PM plan remaining 8-30 Dec</span></div>`;o+=`<div class="note" style="grid-column:1/-1">Volume against due slots, not matched doctor coverage (that is in Daily). Reports pulled ${DA.asofVisits}; last recorded visit 7 Dec. Plan cutoff 7 Dec, from the CRM plans pulled 8 Dec.</div>`}}}
 else if(sm.prev!=null)o+=`<div><b>${f1(sm.prev)}</b><span>Previous cycle per day</span></div><div><b class="${sm.chg>=0?'gt':'rt'}">${sm.chg>0?'+':''}${f1(sm.chg)}</b><span>Change per day</span></div>`;
 o+='</div></div>';
 o+='<div class="card sc"><h2>Visits per day</h2><table><tr><th>Day</th><th>Visits</th></tr>'+dl.map((d:any)=>`<tr><td>${d[0]}</td><td>${d[1]}</td></tr>`).join('')+`<tr class="b"><td>Total</td><td>${sm.total??''}</td></tr></table></div>`;
 
 return o}
function line(series,labels){const W=640,H=230,p=34;let mx=1.6;const x=i=>p+i*(W-p-10)/(labels.length-1),y=v=>H-24-(v/mx)*(H-40);
let s=`<svg viewBox="0 0 ${W} ${H}" width="100%">`;for(let t=0;t<=1.6;t+=.4)s+=`<line x1="${p}" x2="${W-10}" y1="${y(t)}" y2="${y(t)}" stroke="#ddd"/><text x="2" y="${y(t)+4}">${Math.round(t*100)}%</text>`;
s+=`<line x1="${p}" x2="${W-10}" y1="${y(1)}" y2="${y(1)}" stroke="#c00" stroke-dasharray="4"/>`;labels.forEach((l,i)=>s+=`<text x="${x(i)-6}" y="${H-6}">${l}</text>`);
series.forEach(([n,v,c])=>{s+=`<polyline fill="none" stroke="${c}" stroke-width="2.5" points="${v.map((a,i)=>x(i)+','+y(a)).join(' ')}"/>`;});
s+='</svg><div class="note">'+series.map(([n,v,c])=>`<span style="color:${c}">&#9632;</span> ${n}`).join(' &nbsp; ')+' &nbsp; (red dashed = 100% target)</div>';return s}
function draw(){
nav.innerHTML=tabs.map(([k,n])=>`<button class="${k==cur?'on':''}" data-go="${k}">${n}</button>`).join('');
let h='';
if(cur=='sum'){const S=D.S;const AREA:any={'Tawfeek George':'40% Mansoura + Belqas + Aga','Mounir Borham':'40% Mansoura + Talkha + Nabaroh','Adel Abdelazim':'20% Mansoura + Mit Ghamr + Senbellawein','Mohamed Hamdy':'Dekernes + Manzala + Minyet El Nasr + Gamalia','Hesham Hazem':'55% Damietta + New Damietta + Kafr Saad + Kafr El Batikh','Ahmed Saad':'45% Damietta + Faraskour + Zarqa + Sherbin + Rawda'};h+=`<div class="card"><h2>Sales month: October 2026 (YTD = Jan to Oct 2026). Visit columns: cycle 16-30 Nov 2026 (cycle to date)</h2></div>`;
h+=`<div class="card"><h2>Quick analysis (CRM, 8 Dec 2026, 3:50 AM)</h2><div class="kp" style="margin-top:8px"><div><b>2,155</b><span>Total Freq.</span></div><div><b>2,155</b><span>Total Planned</span></div><div><b>100%</b><span>Frequency Accuracy</span></div><div><b>897</b><span>Total Reports</span></div><div><b>42%</b><span>Plan Achievement (CRM, 8 Dec)</span></div></div></div>`;
h+='<div class="card sc"><table><tr>'+S[3].map((c:any,j:number)=>`<th>${c}</th>`+(j==0?'<th>Area</th>':'')).join('')+'</tr>';
S.slice(4,13).forEach((r,i)=>{h+=`<tr class="${i>=6?'b':''}">`+r.map((v,j)=>{if(j==0)return (i<6?`<td><span class="link" data-go="rep" data-arg="${v}">${v}</span></td>`:`<td>${v}</td>`)+`<td class="l">${i<6?(AREA[v]||''):''}</td>`;
if([1,2,4,5].includes(j))return `<td>${f0(v)}</td>`;if([3,6,7,8,9].includes(j))return `<td class="${cl(v)}">${pc(v)}</td>`;if(j>=10&&j<=12)return `<td>${v==null?'':v.toFixed(1)}</td>`;return `<td>${pc(v)}</td>`}).join('')+'</tr>'});
h+=`</table></div>`}
if(cur=='rep'){h+='<div class="chips">'+allR.map(r=>`<button class="${r==rep?'on':''}" data-go="rep" data-arg="${r}">${r}</button>`).join('')+'</div>';
const s=sRow(rep),a=D.A.find(r=>r[0]==rep);
h+=vtBtns();if(vt=='perf'){h+='<div class="chips vt">'+['AM','PM','PH','Missed','Calls per product','Comments'].map(k=>`<button class="${k==pt?'on':''}" data-pt="${k}">${k}</button>`).join('')+'</div>'+(pt=='Comments'?rcm(rep):pt=='Missed'?missed(rep):pt=='Calls per product'?calls(rep):perf(rep,pt))}else{
h+=`<div class="card"><h2>${rep}</h2><div class="kp"><div><b>${pc(s[3])}</b><span>October achievement</span></div><div><b>${pc(s[6])}</b><span>YTD achievement</span></div><div><b>${f0(s[1])}</b><span>October sales (LE)</span></div><div><b>${f0(s[4])}</b><span>Sales YTD (LE)</span></div><div><b>${s[10].toFixed(1)} / ${s[11].toFixed(1)} / ${s[12].toFixed(1)}</b><span>Visits per day AM / PM / PH (16-30 Nov to date)</span></div><div><b>${pc(s[13])} / ${pc(s[14])}</b><span>Missed 16-30 Nov (to date): accomplished / uncovered</span></div></div></div>`;
if(a)h+=`<div class="card"><h2>Actions</h2><div class="act"><h3>Problem</h3>${a[1]}</div><div class="act"><h3>Focus (what the rep works on)</h3>${a[2]}</div><div class="act"><h3>Plan change</h3>${a[3]}</div><div class="act"><h3>Evidence</h3>${a[4]}</div></div>`;
h+='<div class="card sc"><h2>Products</h2><table><tr>'+D.P[1].map(c=>`<th>${c}</th>`).join('')+'</tr>'+pRows(rep).map(r=>'<tr>'+r.map((v,j)=>j==0?'<td>'+v+'</td>':j==1?'<td class="l">'+v+'</td>':[4,7].includes(j)?`<td class="${cl(v)}">${pc(v)}</td>`:(j>=8?`<td>${f0(v)}</td>`:`<td>${f0(v)}</td>`)).join('')+'</tr>').join('')+totRow(rep)+'</table><div class="note">Total row: sales, targets and calls are summed; Ach % is total sales / total target, not an average of the product percentages. Calls in the total row are product calls (a visit that lists two products counts under both), so they run higher than the visit counts in Performance.</div></div>';
const ach=D.M.slice(2,11),mr=ach.find(r=>r[0]==mkey(rep)),ln=ach.find(r=>r[0]=='Endo line'),co=ach.find(r=>r[0]=='Company');
h+='<div class="card"><h2>Monthly achievement vs Endo line and company</h2>'+line([[rep,mr.slice(1,11),'#0B7C86'],['Endo line',ln.slice(1,11),'#1565C0'],['Company',co.slice(1,11),'#e08a00']],['1','2','3','4','5','6','7','8','9','10'])+'</div>';
const sr=D.M.slice(12).find(r=>r[0]==mkey(rep));if(sr)h+='<div class="card sc"><h2>Sales per month (LE)</h2><table><tr>'+['Month 1','2','3','4','5','6','7','8','9','10','Total'].map(c=>`<th>${c}</th>`).join('')+'</tr><tr>'+sr.slice(1,12).map(v=>`<td>${f0(v)}</td>`).join('')+'</tr></table></div>'}}
if(cur=='perf'){h+='<div class="chips">'+allR.map(r=>`<button class="${r==rep?'on':''}" data-go="perf" data-arg="${r}">${r}</button>`).join('')+'</div><div class="chips vt">'+['AM','PM','PH','Missed','Calls per product','Comments',...(rep==T?['Coach','Daily']:[])].map(k=>`<button class="${k==pt?'on':''}" data-pt="${k}">${k}</button>`).join('')+'</div>'+(pt=='Daily'?(rep==T?dayView():perf(rep,'PM')):pt=='Coach'?(rep==T?coach():perf(rep,'PM')):pt=='Comments'?rcm(rep):pt=='Missed'?missed(rep):pt=='Calls per product'?calls(rep):perf(rep,pt))}
if(cur=='prod'){const ps=['All',...new Set(D.P.slice(2).map(r=>r[1]))];h+='<div class="chips">'+ps.map(p=>`<button class="${p==pf?'on':''}" data-pf="${p}">${p}</button>`).join('')+'</div><div class="card sc"><table><tr>'+D.P[1].map(c=>`<th>${c}</th>`).join('')+'</tr>'+D.P.slice(2).filter(r=>pf=='All'||r[1]==pf).map(r=>'<tr>'+r.map((v,j)=>j==0?`<td><span class="link" data-go="rep" data-arg="${v}">${v}</span></td>`:j==1?'<td class="l">'+v+'</td>':[4,7].includes(j)?`<td class="${cl(v)}">${pc(v)}</td>`:`<td>${f0(v)}</td>`).join('')+'</tr>').join('')+'</table></div><div class="note">Zolmosolan 5 mg sold 0 LE in Oct for all six reps: check supply/stock before judging the reps.</div>'}
if(cur=='mon'){const ach=D.M.slice(2,11);h+='<div class="card"><h2>Monthly achievement (% of target)</h2>'+line([['Mahmoud team',ach[6].slice(1,11),'#0B7C86'],['Endo line',ach[7].slice(1,11),'#1565C0'],['Company',ach[8].slice(1,11),'#e08a00']],['1','2','3','4','5','6','7','8','9','10'])+'</div><div class="card sc"><table><tr><th>Rep</th>'+[1,2,3,4,5,6,7,8,9,10].map(i=>'<th>M'+i+'</th>').join('')+'</tr>'+ach.map((r,i)=>`<tr class="${i>=6?'b':''}">`+r.slice(0,11).map((v,j)=>j?`<td class="${cl(v)}">${pc(v)}</td>`:`<td>${v}</td>`).join('')+'</tr>').join('')+'</table></div><div class="card sc"><h2>Sales (LE)</h2><table><tr><th>Rep</th>'+[1,2,3,4,5,6,7,8,9,10].map(i=>'<th>M'+i+'</th>').join('')+'<th>Total</th></tr>'+D.M.slice(13).map((r,i)=>`<tr class="${i>=6?'b':''}">`+r.slice(0,12).map((v,j)=>j?`<td>${f0(v)}</td>`:`<td>${v}</td>`).join('')+'</tr>').join('')+'</table></div>'}
if(cur=='svc'){const who=(rep&&(rep==T||reps.includes(rep)))?rep:T;const L=SVC.filter((d:any)=>who==T||d.rep==who);const all=who==T;
const sum=(k:string)=>L.reduce((a:number,d:any)=>a+(d[k]||0),0);const pl=sum('plan'),ac=sum('act');const nr=L.filter((d:any)=>!d.has).length;
h+='<div class="chips">'+allR.map(r=>`<button class="${r==who?'on':''}" data-go="svc" data-arg="${r}">${r}</button>`).join('')+'</div>';
sv='Visits';
h+=`<div class="card"><h2>${who}: service doctors</h2><div class="kp"><div><b>${L.length}</b><span>Doctors</span></div><div><b>${f0(sum('cost'))}</b><span>Service cost (LE)</span></div><div><b>${ac} / ${pl}</b><span>Reported / planned visits (CRM)</span></div><div><b>${sum('supn')}</b><span>Supervisor visits in cycle</span></div><div><b>${L.filter((d:any)=>d.st=='uncovered').length}</b><span>Uncovered (not visited in cycle)</span></div><div><b>${nr}</b><span>Not found in CRM plan or reports</span></div></div></div>`;
const rc=(d:any)=>all?`<td class="l">${d.rep}</td>`:'';const rh=all?'<th>Rep</th>':'';
const ar=(t:string)=>/[\u0600-\u06FF]/.test(t);
const ld=(d:any)=>d.last?d.last+(d.lastsrc=='Oct'?' (Oct)':''):'';
const SC:any[]=[['Rep','rep'],['Doctor','dr'],['Speciality','sp'],['Brick','brick'],['Service type','type'],['Service cost (LE)','cost'],['Planned','plan'],['Reported','act'],['Status','st'],['Visit dates (cycle)','n'],['Supervisor visits','supn'],['Supervisor visit dates','supn'],['Last visit','lastv'],['Methyltechno: ladder of adaptation','met'],['Vita D3: ladder of adaptation','vit'],['Comment from the last visit','cm']].filter(c=>all||c[1]!='rep');const arw=(k:string)=>k==ssc?(sdir>0?' ▲':' ▼'):' ↕';
const LS=ssc?L.slice().sort((a:any,b:any)=>{const g=(d:any)=>ssc=='lastv'?(d.last?Date.parse(d.last):null):d[ssc];const x=g(a),y=g(b);const bx=x==null||x==='',by=y==null||y==='';if(bx&&by)return 0;if(bx)return 1;if(by)return -1;return (typeof x=='number'&&typeof y=='number'?x-y:String(x).localeCompare(String(y),'en',{sensitivity:'base'}))*sdir}):L;
if(sv=='Visits'){h+=`<div class="card sc"><table class="svt"><tr>${SC.map(c=>`<th class="srt" data-sc="${c[1]}">${c[0]}${arw(c[1])}</th>`).join('')}</tr>`+LS.map((d:any)=>`<tr>${rc(d)}<td class="l dn">${d.dr}${d.note?`<br><span class="note">${d.note}</span>`:''}</td><td class="l">${d.sp}</td><td class="l">${d.brick}</td><td class="l">${d.type}</td><td>${f0(d.cost)}</td><td>${d.plan??''}</td><td>${d.act??''}</td><td class="${d.st=='uncovered'?'r':''}">${d.st}</td><td class="l">${d.dates}</td><td>${d.has?d.supn:''}</td><td class="l">${d.supd}</td><td class="l">${ld(d)}</td><td class="l">${d.met}</td><td class="l">${d.vit}</td><td class="l cm" dir="${ar(d.cm)?'rtl':'ltr'}">${d.cm}</td></tr>`).join('')+`<tr class="b">${all?'<td></td>':''}<td class="l">Total</td><td></td><td></td><td></td><td>${f0(sum('cost'))}</td><td>${pl}</td><td>${ac}</td><td></td><td></td><td>${sum('supn')}</td><td></td><td></td><td></td><td></td><td></td></tr></table></div>`}
if(sv=='Ladder'){h+=`<div class="card sc"><table><tr>${rh}<th>Doctor</th><th>Service cost (LE)</th><th>Methyltechno: ladder of adaptation</th><th>Vita D3: ladder of adaptation</th><th>Last visit</th></tr>`+L.map((d:any)=>`<tr>${rc(d)}<td class="l">${d.dr}${d.note?`<br><span class="note">${d.note}</span>`:''}</td><td>${f0(d.cost)}</td><td class="l">${d.met}</td><td class="l">${d.vit}</td><td class="l">${ld(d)}</td></tr>`).join('')+'</table></div>'}
if(sv=='Comments'){h+=`<div class="card sc"><table><tr>${rh}<th>Doctor</th><th>Service cost (LE)</th><th>Last visit</th><th>Comment from the last visit</th></tr>`+L.map((d:any)=>`<tr>${rc(d)}<td class="l">${d.dr}${d.note?`<br><span class="note">${d.note}</span>`:''}</td><td>${f0(d.cost)}</td><td class="l">${ld(d)}</td><td class="l cm" dir="${ar(d.cm)?'rtl':'ltr'}">${d.cm}</td></tr>`).join('')+'</table></div>'}}
if(cur=='notes')h+='<div class="card"><h2>Sources and assumptions</h2>'+D.N.slice(1).map(t=>`<p>${t}</p>`).join('')+'</div>';
m.innerHTML=h;applyQ();const dp=document.getElementById('daypick') as HTMLInputElement|null;if(dp)dp.addEventListener('change',()=>{day=dp.value;draw()});const up=document.getElementById('userpick') as HTMLSelectElement|null;if(up)up.addEventListener('change',()=>{usrSel=up.value;draw()})}
function applyQ(){let bx=document.getElementById('srchbox') as HTMLInputElement|null;if(!bx){const w=document.createElement('div');w.className='srch';w.innerHTML='<input id="srchbox" type="search" placeholder="Search in this tab (doctor, rep, product...)">';m.parentElement!.insertBefore(w,m);bx=w.firstChild as HTMLInputElement;bx.addEventListener('input',()=>applyQ())}
const q=bx.value.trim().toLowerCase();let hid=0;m.querySelectorAll('tr').forEach((r:any)=>{if(r.querySelector('th')||r.classList.contains('b')){return}const hit=!q||r.textContent.toLowerCase().includes(q);r.style.display=hit?'':'none'});m.querySelectorAll('p').forEach((r:any)=>{r.style.display=!q||r.textContent.toLowerCase().includes(q)?'':'none'})}

        const onClick = (e: Event) => {
            const t = (e.target as HTMLElement).closest('[data-go],[data-pf],[data-vt],[data-pt],[data-sv],[data-sc],[data-day],[data-dtab]') as HTMLElement | null;
            if (!t) return;
            if (t.dataset.sc !== undefined) { if (ssc === t.dataset.sc) sdir = -sdir; else { ssc = t.dataset.sc; sdir = 1; } draw(); return; }
            if (t.dataset.sv !== undefined) { sv = t.dataset.sv; draw(); return; }
            if (t.dataset.day !== undefined) { day = t.dataset.day; draw(); return; }
            if (t.dataset.dtab !== undefined) { dtab = t.dataset.dtab; draw(); return; }
            if (t.dataset.pt !== undefined) { pt = t.dataset.pt; draw(); return; }
            if (t.dataset.vt !== undefined) { vt = t.dataset.vt; draw(); return; }
            if (t.dataset.pf !== undefined) { pf = t.dataset.pf; draw(); return; }
            if (t.closest('#nav')) { rep = T; vt = 'ov'; }
            go(t.dataset.go as string, t.dataset.arg);
        };
        root.current!.addEventListener('click', onClick);
        draw();
        return () => root.current?.removeEventListener('click', onClick);
    }, []);
    return <div className="endo" ref={root}>
        <header><h1>Team follow up <button className="exp" onClick={exportXls} title="Download the tables shown in this tab as an Excel file">Export to Excel</button></h1><nav id="nav"></nav></header>
        <main id="m"></main>
    </div>;
}
