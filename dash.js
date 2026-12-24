// Home dashboard, site selector and salary sheet upload
document.head.insertAdjacentHTML('beforeend',`<style>
main{max-width:none;margin:0}nav{flex-direction:column}
@media screen and (min-width:700px){main,header{margin-left:200px}nav{position:fixed;left:0;top:0;bottom:0;width:168px;padding:16px;background:#0b463b;flex-wrap:nowrap;overflow:auto}}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px}
.card{background:#fff;padding:14px;border-radius:6px}.card b{display:block;font-size:24px}
</style>`);
document.head.append(Object.assign(document.createElement('script'),{src:'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js'}));
const oldDraw=draw;
let picked=false,site='',report='';
tab='Home';co='VEPL';

async function all(t,m){ // the database returns at most 1000 rows per request
  let out=[];
  for(let i=0;;i+=1000){
    let q=db.from(t).select();if(m)q=q.eq('month',m);
    q=t==='employees'?q.order('name').order('id'):q.order('employee_id');
    const d=ok(await q.range(i,i+999));out=out.concat(d);if(d.length<1000)return out;
  }
}
load=async function(){
  cfg=ok(await db.from('settings').select().maybeSingle());
  if(!cfg){app.innerHTML='<p>This login has no access yet. Ask the admin to add it.</p>';return}
  if(!picked){const r=ok(await db.from('attendance').select('month').order('month',{ascending:false}).limit(1));if(r.length){month=r[0].month;picked=true}}
  emps=await all('employees');
  att=Object.fromEntries((await all('attendance',month)).map(a=>[a.employee_id,a]));
  saved=Object.fromEntries((await all('payroll',month)).map(p=>[p.employee_id,p.data]));
  draw();
};

draw=function(){
  const every=emps,sites=[...new Set(every.map(e=>e.site))].sort();
  if(site)emps=every.filter(e=>e.site===site);
  oldDraw();emps=every;
  const nav=$('nav');
  nav.insertAdjacentHTML('afterbegin',`<button id="home" class="${tab==='Home'?'on':''}">Home</button><select id="site" aria-label="Site"><option value="">All sites</option>${sites.map(s=>`<option ${s===site?'selected':''}>${esc(s)}</option>`).join('')}</select>`);
  nav.insertAdjacentHTML('beforeend',`<button id="up" class="${tab==='Upload'?'on':''}">Upload sheet</button>`);
  $('#home').onclick=()=>{tab='Home';draw()};
  $('#up').onclick=()=>{tab='Upload';report='';draw()};
  $('#site').onchange=x=>{site=x.target.value;draw()};
  if(tab!=='Home'&&tab!=='Upload')return;
  while(nav.nextSibling)nav.nextSibling.remove();
  nav.parentNode.insertAdjacentHTML('beforeend','<div id="page"></div>');
  if(tab==='Upload')return upload(sites);
  const table=(h,r)=>`<div class="box"><table><tr>${h.map(x=>'<th>'+x).join('')}</tr>${r}</table></div>`;
  const yes=(e,k)=>saved[e.id]&&+saved[e.id][k]>0;
  const stats=l=>[l.filter(e=>e.active).length,l.filter(e=>yes(e,'pf')).length,l.filter(e=>yes(e,'esic')).length];
  const l=every.filter(e=>!site||e.site===site),[act,pf,esi]=stats(l);
  const cards=[['Active employees',act],['Exited',l.length-act],['Active in PF',pf],['Active in ESIC',esi],['Attendance entered',l.filter(e=>att[e.id]).length]];
  let h=`<h2>${esc(site||'All sites')} — ${month}</h2><div class="cards">${cards.map(([a,b])=>`<div class="card">${a}<b>${b}</b></div>`).join('')}</div>`;
  if(!site){
    h+='<h3>Sites (select one for details)</h3>'+table(['Site','Active','In PF','In ESIC'],sites.map(s=>`<tr><td><button data-site="${esc(s)}">${esc(s)}</button>${stats(every.filter(e=>e.site===s)).map(n=>'<td>'+n).join('')}`).join(''));
  }else{
    const des={};l.filter(e=>e.active).forEach(e=>{const d=e.designation||'Not given';des[d]=(des[d]||0)+1});
    h+='<h3>Designation</h3>'+table(['Designation','Employees'],Object.entries(des).sort((a,b)=>b[1]-a[1]).map(([d,n])=>`<tr><td>${esc(d)}<td>${n}`).join(''));
    h+='<h3>Employees</h3>'+table(['Name','Company','Designation','Paid days','PF','ESIC','Bank details'],l.map(e=>`<tr><td>${esc(e.name)}<td>${e.company}<td>${esc(e.designation)}<td>${att[e.id]?.days??'-'}<td>${yes(e,'pf')?'Yes':'No'}<td>${yes(e,'esic')?'Yes':'No'}<td>${e.bank_account&&e.ifsc?'Complete':'Missing'}`).join(''));
  }
  $('#page').innerHTML=h;
  app.querySelectorAll('[data-site]').forEach(b=>b.onclick=()=>{site=b.dataset.site;draw()});
};

// Reads every tab of a salary sheet that has a NAME column
function parse(wb){
  const out=[];
  for(const n of wb.SheetNames){
    const rows=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:null});
    const at=rows.findIndex(r=>r.some(c=>String(c).trim()==='NAME'));if(at<0)continue;
    const head=rows[at].map(c=>String(c??'').trim());
    for(const r of rows.slice(at+1)){
      const d=Object.fromEntries(head.map((k,i)=>[k,r[i]]));
      if(typeof d['SL NO']!=='number'||!d.NAME)continue;
      const num=k=>Math.round((+d[k]||0)*100)/100,txt=k=>String(d[k]??'').trim()||null;
      const uan=txt('UAN NO'),gross=num('GROSS SALARY'),ot=num('OT AMOUNT'),basic=num('PF PRESENT SALARY'),pf=num('PF DEDUCTION'),esic=num('ESIC'),pt=num('PT'),deductions=num('TOTAL DEDUCTION'),rate=num('GROSS RATE (MONTH)'),min=num('PF BASIC (NEW WAGES)');
      out.push({name:txt('NAME'),designation:txt('DESIGNATION'),uan:/^\d{12}$/.test(uan)?uan:null,bank:txt('Bank Account No'),ifsc:txt('ISFC Code'),rate,basicRate:Math.min(min,rate),days:num('TOTAL PAID DAYS'),basic,hra:0,allow:Math.round((gross-basic-ot)*100)/100,ot,gross,pf,esic,pt,deductions,advance:Math.round((deductions-pf-esic-pt)*100)/100,net:num('NET SALARY')});
    }
  }
  return out;
}

function upload(sites){
  $('#page').innerHTML=`<h2>Upload salary sheet</h2><p>The sheet's own figures are saved as locked salary records.</p>
  <p><select id="uc"><option>VEPL</option><option>VE</option></select> <input id="us" list="sl" placeholder="Site name"><datalist id="sl">${sites.map(s=>`<option value="${esc(s)}">`).join('')}</datalist> <input id="um" type="month" value="${month}" aria-label="Salary month"> <input id="uf" type="file" accept=".xlsx"> <button id="ug">Upload</button></p><div>${report}</div>`;
  $('#ug').onclick=async()=>{
    const c=$('#uc').value,s=$('#us').value.trim().toUpperCase(),m=$('#um').value,f=$('#uf').files[0];
    if(!s||!m||!f)return alert('Choose the site, month and file.');
    const rows=parse(XLSX.read(await f.arrayBuffer()));
    if(!rows.length)return alert('No employee rows found in this file.');
    const total=Math.round(rows.reduce((t,r)=>t+r.net,0)).toLocaleString('en-IN');
    if(!confirm(`${rows.length} employees, net total ₹${total}.\nSite ${s}, company ${c}, month ${m}.\nSalary records will be locked. Continue?`))return;
    $('#ug').disabled=true;$('#ug').textContent='Uploading…';
    await save(rows,c,s,m);
  };
}

async function save(rows,c,s,m){
  const list=await all('employees'),had=new Set((await all('payroll',m)).map(p=>p.employee_id)),there=new Set((await all('attendance',m)).map(a=>a.employee_id));
  const low=v=>String(v).toLowerCase(),banks=new Set(list.map(e=>e.bank_account)),used=new Set(),notes=[],todo=[],add=[];
  for(const r of rows){
    const e=list.find(x=>r.uan&&x.uan===r.uan)||list.find(x=>r.bank&&x.bank_account===r.bank&&low(x.name)===low(r.name))||list.find(x=>!r.uan&&x.site===s&&x.company===c&&low(x.name)===low(r.name));
    const key=r.uan||r.bank||low(r.name);
    if(used.has(key)){notes.push(r.name+': appears twice in the file, second row skipped');continue}
    used.add(key);
    if(e&&had.has(e.id)){notes.push(r.name+': already has a locked record for this month, skipped');continue}
    if(e&&there.has(e.id)&&(e.site!==s||e.company!==c)){notes.push(r.name+': already has attendance at '+e.site+', skipped');continue}
    const v={name:r.name,company:c,site:s,designation:r.designation,basic:r.basicRate,allowance:Math.max(Math.round((r.rate-r.basicRate)*100)/100,0),uan:r.uan,ifsc:r.ifsc,active:true};
    if(e){ok(await db.from('employees').update(v).eq('id',e.id));todo.push([r,e.id])}
    else{
      v.bank_account=r.bank&&!banks.has(r.bank)?r.bank:null;
      if(r.bank&&!v.bank_account)notes.push(r.name+': bank account '+r.bank+' is also used by another employee, check it');
      banks.add(r.bank);add.push([r,v]);
    }
  }
  for(let i=0;i<add.length;i+=200){
    const part=add.slice(i,i+200),got=ok(await db.from('employees').insert(part.map(x=>x[1])).select('id'));
    part.forEach((x,j)=>todo.push([x[0],got[j].id]));
  }
  if(todo.length)ok(await db.from('attendance').upsert(todo.map(([r,id])=>({employee_id:id,month:m,days:r.days,ot:Math.max(r.ot,0),advance:Math.max(r.advance,0)}))));
  const pay=[];
  for(const [r,id] of todo){
    if(r.net<0){notes.push(r.name+': net pay is '+r.net+', salary not locked');continue}
    if(Math.abs(r.gross-r.deductions-r.net)>1){notes.push(r.name+': gross, deductions and net do not match, salary not locked');continue}
    if(!r.bank||!r.ifsc)notes.push(r.name+': bank account or IFSC missing');
    const {uan,rate,basicRate,...d}=r;
    pay.push({employee_id:id,month:m,data:{...d,uan,company:c,site:s}});
  }
  if(pay.length)ok(await db.from('payroll').insert(pay));
  report=`<h3>Done: ${todo.length} employees uploaded, ${pay.length} salary records locked</h3><ul>${notes.map(n=>'<li>'+esc(n)).join('')}</ul>`;
  month=m;site=s;picked=true;await load();
}
db.auth.getSession().then(r=>{if(r.data.session)load()});
