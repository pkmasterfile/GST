/* GSTR-1 JSON (12 months) -> Excel. Runs entirely in the browser. */
function lib(global, file) {
  if (window[global]) return Promise.resolve();
  return new Promise((ok, fail) => {
    const s = document.createElement("script");
    s.src = new URL("../../vendor/" + file, import.meta.url).href;
    s.onload = ok;
    s.onerror = () => { s.remove(); fail(new Error(file + " load aagala")); };
    document.head.append(s);
  });
}

export async function mount(root) {
await Promise.all([lib("JSZip", "jszip.min.js"), lib("ExcelJS", "exceljs.min.js")]);
root.innerHTML = `<div class="j2x-bar">
  <label class="d-flex align-items-center gap-2 mb-0">Financial Year <select id="j2x-fy" class="form-select form-select-sm"></select></label>
  <label class="btn btn-sm btn-j2x-select mb-0"><i class="fa-solid fa-folder-open me-1"></i>Select All Files<input id="j2x-bulk" type="file" multiple accept=".zip,.json" hidden></label>
  <button type="button" id="j2x-go" class="btn btn-sm btn-j2x-excel" disabled>Download Excel</button>
  <button type="button" id="j2x-clr" class="btn btn-sm btn-j2x-clear">Clear</button>
</div>
<div id="j2x-msg" class="j2x-msg"></div>
<div id="j2x-grid" class="j2x-grid"></div>
<div id="j2x-tally" class="j2x-tally d-none">
  <h5 class="font-display">Tally Export (B2B Sales)</h5>
  <div class="j2x-fields" id="j2x-ledgers"></div>
  <div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mt-3 mb-2">
    <strong>Party ledger names (as in Tally)</strong>
    <label class="btn btn-sm btn-j2x-clear mb-0">Load names from Tally JSON<input id="j2x-daybook" type="file" accept=".json" hidden></label>
  </div>
  <div class="d-flex gap-2 flex-wrap mb-2">
    <button type="button" id="j2x-tpl" class="btn btn-sm btn-j2x-clear">Download Party List Excel</button>
    <label class="btn btn-sm btn-j2x-clear mb-0">Upload Party List Excel<input id="j2x-plist" type="file" accept=".xlsx" hidden></label>
  </div>
  <div id="j2x-parties"></div>
  <datalist id="j2x-names"></datalist>
  <div class="small text-muted-soft my-2" id="j2x-tnote"></div>
  <label class="d-flex align-items-center gap-2 small mb-2"><input type="checkbox" id="j2x-alsofix">Also create Sales, Tax and Round Off ledgers (only if they are not in Tally)</label>
  <button type="button" id="j2x-ldl" class="btn btn-sm btn-j2x-clear">Download Ledger XML</button>
  <button type="button" id="j2x-xdl" class="btn btn-sm btn-j2x-select">Download Sales XML</button>
  <button type="button" id="j2x-tdl" class="btn btn-sm btn-j2x-select">Download Tally JSON</button>
</div>`;
const MN=['April','May','June','July','August','September','October','November','December','January','February','March'];
const $=id=>root.querySelector('#j2x-'+id);
let data={},gstin=null;   // data[slot]={name,jsons:[]}
const now=new Date(),cur=now.getMonth()>=3?now.getFullYear():now.getFullYear()-1;
for(let y=cur;y>=2017;y--)$('fy').add(new Option(y+'-'+String(y+1).slice(2),y));
const slotOf=fp=>({i:(+fp.slice(0,2)+8)%12,fy:+fp.slice(0,2)>=4?+fp.slice(2):+fp.slice(2)-1});
const label=(i,fy=+$('fy').value)=>MN[i]+' '+(i<9?fy:fy+1);
const msg=(t,c='err')=>{const d=document.createElement('div');d.className=c;d.textContent=t;$('msg').append(d)};

async function read(file){
  let texts=[];
  if(/\.zip$/i.test(file.name)){
    const z=await JSZip.loadAsync(file);
    for(const e of Object.values(z.files))if(!e.dir&&/\.json$/i.test(e.name))texts.push(await e.async('string'));
  }else texts.push(await file.text());
  if(!texts.length)throw 'No JSON file found inside the ZIP.';
  const js=texts.map(t=>{try{return JSON.parse(t.replace(/^\uFEFF/,''))}catch(e){throw 'The JSON file is damaged and cannot be read.'}});
  for(const j of js){
    if(!j||!/^(0[1-9]|1[0-2])\d{4}$/.test(j.fp)||!j.gstin)throw 'This is not a GSTR-1 JSON file.';
    if(j.fp!==js[0].fp||j.gstin!==js[0].gstin)throw 'The ZIP contains files for different months or GSTINs.';
  }
  return js;
}
async function add(files,target){
  $('msg').textContent='';
  let auto=target==null;
  // bulk upload on an empty screen: take the FY from the first good file
  let setFy=auto&&!Object.keys(data).length;
  for(const f of files){
    try{
      const js=await read(f),{fp,gstin:g}=js[0],s=slotOf(fp);
      if(setFy){if([...$('fy').options].some(o=>+o.value===s.fy))$('fy').value=s.fy;setFy=false}
      const fileMonth=label(s.i,s.fy);
      if(s.fy!==+$('fy').value)throw `Wrong financial year. This file is for ${fileMonth}, but FY ${$('fy').selectedOptions[0].text} is selected.`;
      if(!auto&&s.i!==target)throw `Wrong month. A ${fileMonth} file was uploaded in the ${label(target)} box.`;
      if(gstin&&g!==gstin)throw `GSTIN mismatch. This file belongs to ${g}; earlier files belong to ${gstin}.`;
      const sig=JSON.stringify(js);
      const old=data[s.i];
      if(old){
        if(old.sigs.includes(sig))throw `The ${fileMonth} file has already been uploaded.`;
        // second part of the same month (large returns come as several files)
        if(!confirm(`A file for ${fileMonth} is already uploaded.\nClick OK if this is another part of the same month.\nOtherwise click Cancel. To replace the file, remove the existing one first.`))continue;
        old.jsons.push(...js);old.sigs.push(sig);old.names.push(f.name);
      }else data[s.i]={jsons:js,sigs:[sig],names:[f.name]};
      gstin=g;
    }catch(e){msg(f.name+' : '+(typeof e==='string'?e:'Unable to open the file.'))}
  }
  draw();
}
function draw(){
  const g=$('grid');g.textContent='';
  MN.forEach((_,i)=>{
    const d=data[i],el=document.createElement('div');el.className='m'+(d?' ok':'');
    const b=document.createElement('b');b.textContent=label(i)+(d?' ✔':'');el.append(b);
    const s=document.createElement('small');s.textContent=d?d.names.join(', '):'Click or drop file';el.append(s);
    if(d){const a=document.createElement('a');a.href='#';a.textContent=' Remove';a.onclick=e=>{e.preventDefault();e.stopPropagation();delete data[i];if(!Object.keys(data).length)gstin=null;$('msg').textContent='';draw()};el.append(a)}
    el.onclick=()=>{const p=document.createElement('input');p.type='file';p.multiple=true;p.accept='.zip,.json';p.onchange=()=>add([...p.files],i);p.click()};
    el.ondragover=e=>e.preventDefault();
    el.ondrop=e=>{e.preventDefault();add([...e.dataTransfer.files],i)};
    g.append(el);
  });
  const n=Object.keys(data).length;
  $('go').disabled=!n;$('fy').disabled=!!n;
  renderTally();
  $('go').textContent=n?`Download Excel (${n} ${n>1?'months':'month'})`:'Download Excel';
}
window.ondragover=window.ondrop=e=>e.preventDefault();
$('bulk').onchange=e=>{add([...e.target.files]);e.target.value=''};

/* ---------- Tally JSON (B2B sales, accounting voucher) ---------- */
const STATES={'01':'Jammu & Kashmir','02':'Himachal Pradesh','03':'Punjab','04':'Chandigarh','05':'Uttarakhand','06':'Haryana','07':'Delhi','08':'Rajasthan','09':'Uttar Pradesh','10':'Bihar','11':'Sikkim','12':'Arunachal Pradesh','13':'Nagaland','14':'Manipur','15':'Mizoram','16':'Tripura','17':'Meghalaya','18':'Assam','19':'West Bengal','20':'Jharkhand','21':'Odisha','22':'Chhattisgarh','23':'Madhya Pradesh','24':'Gujarat','26':'Dadra & Nagar Haveli and Daman & Diu','27':'Maharashtra','29':'Karnataka','30':'Goa','31':'Lakshadweep','32':'Kerala','33':'Tamil Nadu','34':'Puducherry','35':'Andaman & Nicobar Islands','36':'Telangana','37':'Andhra Pradesh','38':'Ladakh'};
const LEDGERS=[['sales','Sales ledger','Sales'],['cgst','CGST ledger','CGST OUTPUT'],['sgst','SGST ledger','SGST OUTPUT'],['igst','IGST ledger','IGST OUTPUT'],['cess','Cess ledger','CESS OUTPUT'],['round','Round off ledger','Round Off']];
const store=(k,v)=>{try{if(v===undefined)return JSON.parse(localStorage.getItem(k)||'{}');localStorage.setItem(k,JSON.stringify(v))}catch{return {}}};
const led=store('j2x_ledgers'),parties=store('j2x_parties');
LEDGERS.forEach(([k,title,def])=>{
  const l=document.createElement('label');l.textContent=title;
  const i=document.createElement('input');i.className='form-control form-control-sm';i.value=led[k]||def;led[k]=i.value;
  i.oninput=()=>{led[k]=i.value.trim();store('j2x_ledgers',led)};
  l.append(i);$('ledgers').append(l);
});
const allJsons=()=>Object.keys(data).map(Number).sort((a,b)=>a-b).flatMap(i=>data[i].jsons);
const ctins=()=>[...new Set(allJsons().flatMap(j=>A(j.b2b).map(p=>p.ctin)))];
function renderTally(){
  const list=ctins();
  $('tally').classList.toggle('d-none',!Object.keys(data).length);
  $('tdl').disabled=$('ldl').disabled=$('tpl').disabled=$('xdl').disabled=!list.length;
  $('parties').textContent='';
  for(const c of list){
    const l=document.createElement('label');l.className='j2x-party';
    const s=document.createElement('span');s.textContent=c;
    const i=document.createElement('input');i.className='form-control form-control-sm';i.value=parties[c]||'';i.placeholder='Party ledger name';i.setAttribute('list','j2x-names');
    i.oninput=()=>{parties[c]=i.value.trim();store('j2x_parties',parties)};
    l.append(s,i);$('parties').append(l);
  }
  const other=allJsons().some(j=>['b2cs','b2cl','cdnr','cdnur','exp','b2ba','cdnra','at','txpd'].some(k=>A(j[k]).length));
  $('tnote').textContent='Only B2B sales invoices are exported.'+(other?' This data also has B2C, credit/debit notes, exports, amendments or advances. Please enter those in Tally separately.':'')+' Do not import invoices that are already in Tally.';
}
$('daybook').onchange=async e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  $('msg').textContent='';
  try{
    const b=new Uint8Array(await f.arrayBuffer());
    const enc=b[0]===255&&b[1]===254?'utf-16le':b[0]===254&&b[1]===255?'utf-16be':'utf-8';
    const j=JSON.parse(new TextDecoder(enc).decode(b).replace(/^\uFEFF/,''));
    // Group Summary export: ledger names only (no GSTIN), so offer them as a pick list
    if(j.dspaccbody){
      const names=[...new Set(A(j.dspaccbody.dspaccline).map(x=>x.dspaccname?.dspdispname).filter(Boolean))];
      names.forEach(n=>known.add(norm(n)));
      $('names').replaceChildren(...names.map(n=>new Option(n)));
      return msg(`${names.length} ledger name(s) loaded. Click a party name box and choose the matching name.`,'good');
    }
    const vs=j.tallymessage;
    if(!Array.isArray(vs))throw 0;
    for(const v of vs){
      if(v.metadata?.type==='Ledger')known.add(norm(v.metadata.name||v.name||''));
      for(const e of A(v.allledgerentries))known.add(norm(e.ledgername));
    }
    // Match on GSTIN when present, else on PAN (characters 3-12 of the GSTIN)
    const found={};
    for(const c of ctins()){
      const names=key=>[...new Set(vs.filter(v=>(v[key[0]]||'').toUpperCase()===key[1]).map(v=>v.partyledgername).filter(Boolean))];
      // Masters export: a ledger record that carries this GSTIN anywhere inside it
      let n=[...new Set(vs.filter(v=>v.metadata?.type==='Ledger'&&JSON.stringify(v).toUpperCase().includes('"'+c+'"')).map(v=>v.metadata.name||v.name).filter(Boolean))];
      if(!n.length)n=names(['partygstin',c]);
      if(!n.length)n=names(['consigneepinnumber',c.slice(2,12)]);
      if(n.length===1)found[c]=n[0];
    }
    Object.assign(parties,found);store('j2x_parties',parties);renderTally();
    msg(`Filled ${Object.keys(found).length} of ${ctins().length} party names. Please verify them.`,'good');
  }catch{msg('Unsupported file. Upload a Tally Day Book or Group Summary JSON export.')}
};
const known=new Set();
const norm=n=>String(n).replace(/\s+/g,' ').trim().toLowerCase();
const xml=t=>String(t).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
$('ldl').onclick=()=>{
  $('msg').textContent='';
  const missing=ctins().filter(c=>!parties[c]);
  if(missing.length)return msg('Enter the party ledger name for: '+missing.join(', '));
  const out=new Map();
  const tag=(k,v)=>`<${k}>${xml(v)}</${k}>`;
  const add=(name,parent,extra='')=>{if(name&&!known.has(norm(name)))out.set(name,`<TALLYMESSAGE xmlns:UDF="TallyUDF"><LEDGER NAME="${xml(name)}" ACTION="Create"><NAME.LIST>${tag('NAME',name)}</NAME.LIST>${tag('PARENT',parent)}${extra}</LEDGER></TALLYMESSAGE>`)};
  for(const c of ctins()){
    const state=STATES[c.slice(0,2)]||'';
    add(parties[c],'Sundry Debtors',tag('ISBILLWISEON','Yes')+tag('COUNTRYOFRESIDENCE','India')+tag('LEDSTATENAME',state)+tag('PARTYGSTIN',c)+tag('GSTREGISTRATIONTYPE','Regular')+tag('INCOMETAXNUMBER',c.slice(2,12))
      +`<LEDGSTREGDETAILS.LIST>${tag('APPLICABLEFROM','20170701')}${tag('GSTREGISTRATIONTYPE','Regular')}${tag('GSTIN',c)}${tag('PLACEOFSUPPLY',state)}</LEDGSTREGDETAILS.LIST>`
      +`<LEDMAILINGDETAILS.LIST>${tag('APPLICABLEFROM','20170701')}${tag('MAILINGNAME',parties[c])}${tag('STATE',state)}${tag('COUNTRY','India')}</LEDMAILINGDETAILS.LIST>`);
  }
  if($('alsofix').checked){
    add(led.sales,'Sales Accounts');
    const used=new Set(vouchers().flatMap(v=>v.allledgerentries.map(e=>e.ledgername)));
    for(const k of ['cgst','sgst','igst','cess'])if(used.has(led[k]))add(led[k],'Duties & Taxes',tag('TAXTYPE','GST'));
    if(used.has(led.round))add(led.round,'Indirect Expenses');
  }
  if(!out.size)return msg('All these ledgers already exist in the Tally file you loaded.','good');
  const x=`<?xml version="1.0" encoding="UTF-8"?><ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>All Masters</REPORTNAME></REQUESTDESC><REQUESTDATA>${[...out.values()].join('')}</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>`;
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([x],{type:'text/xml'}));a.download=`Tally Ledgers ${gstin}.xml`;a.click();
  msg(`Ledger XML downloaded: ${[...out.keys()].join(', ')}`,'good');
};
$('tpl').onclick=async()=>{
  const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('Parties');
  ws.columns=[{header:'GSTIN',width:22},{header:'Party Name',width:70}];
  ws.getRow(1).font={bold:true};
  // every saved party plus the ones in the files now loaded
  for(const c of [...new Set([...ctins(),...Object.keys(parties)])])ws.addRow([c,parties[c]||'']);
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([await wb.xlsx.writeBuffer()]));a.download='Party List.xlsx';a.click();
};
$('plist').onchange=async e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  $('msg').textContent='';
  try{
    const wb=new ExcelJS.Workbook();await wb.xlsx.load(await f.arrayBuffer());
    const GS=/^\d{2}[A-Z0-9]{13}$/;let count=0;
    wb.eachSheet(ws=>{
      let col=0;
      ws.eachRow(row=>{
        const cells=[];row.eachCell((c,n)=>cells[n]=String(c.text??'').trim());
        const g=cells.find(v=>v&&GS.test(v.toUpperCase()));
        if(!g){const i=cells.findIndex(v=>v&&/name|party|ledger|customer/i.test(v)&&!/gst/i.test(v));if(i>0)col=i;return}
        const name=col?cells[col]:cells.find(v=>v&&v!==g&&/[a-z]{2}/i.test(v));
        if(name){parties[g.toUpperCase()]=name;count++}
      });
    });
    if(!count)return msg('No GSTIN with a party name was found in this Excel file.');
    store('j2x_parties',parties);renderTally();
    const left=ctins().filter(c=>!parties[c]);
    msg(`${count} party name(s) loaded.`+(left.length?' Name still needed for: '+left.join(', '):''),'good');
  }catch{msg('Unable to read this file. Upload an .xlsx Excel file.')}
};
$('xdl').onclick=()=>{
  $('msg').textContent='';
  const missing=ctins().filter(c=>!parties[c]);
  if(missing.length)return msg('Enter the party ledger name for: '+missing.join(', '));
  if(LEDGERS.some(([k])=>!led[k]))return msg('Please fill in all ledger names.');
  const tag=(k,v)=>`<${k}>${xml(v)}</${k}>`,yn=b=>b?'Yes':'No';
  const list=vouchers();
  const body=list.map(v=>{
    const lines=v.allledgerentries.map(e=>'<ALLLEDGERENTRIES.LIST>'+tag('LEDGERNAME',e.ledgername)+tag('ISDEEMEDPOSITIVE',yn(e.isdeemedpositive))+tag('ISPARTYLEDGER',yn(e.ispartyledger))+tag('AMOUNT',e.amount)
      +(e.billallocations||[]).map(b=>'<BILLALLOCATIONS.LIST>'+tag('NAME',b.name)+tag('BILLTYPE',b.billtype)+tag('AMOUNT',b.amount)+'</BILLALLOCATIONS.LIST>').join('')
      +(e.ratedetails||[]).map(r=>'<RATEDETAILS.LIST>'+tag('GSTRATEDUTYHEAD',r.gstratedutyhead)+tag('GSTRATEVALUATIONTYPE',r.gstratevaluationtype)+tag('GSTRATE',r.gstrate)+'</RATEDETAILS.LIST>').join('')
      +'</ALLLEDGERENTRIES.LIST>').join('');
    return '<TALLYMESSAGE xmlns:UDF="TallyUDF"><VOUCHER VCHTYPE="Sales" ACTION="Create" OBJVIEW="Accounting Voucher View">'
      +['date','effectivedate','vouchertypename','vouchernumber','partyledgername','partyname','basicbuyername','partymailingname','partygstin','gstregistrationtype','countryofresidence','statename','placeofsupply','cmpgststate','persistedview']
        .map(k=>tag(k.toUpperCase(),v[k])).join('')+tag('REFERENCE',v.vouchernumber)+tag('ISINVOICE','No')+lines+'</VOUCHER></TALLYMESSAGE>';
  }).join('');
  const x=`<?xml version="1.0" encoding="UTF-8"?><ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>Vouchers</REPORTNAME></REQUESTDESC><REQUESTDATA>${body}</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>`;
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([x],{type:'text/xml'}));a.download=`Tally Sales ${gstin} FY ${$('fy').selectedOptions[0].text}.xml`;a.click();
  msg(`Sales XML downloaded with ${list.length} sales vouchers.`,'good');
};
const paise=x=>Math.round(num(x)*100);
function vouchers(){
  const out=[];
  for(const j of allJsons())for(const p of A(j.b2b))for(const v of A(p.inv)){
    const name=parties[p.ctin],ymd=v.idt.split('-').reverse().join('');
    const rows=items(v),sum=k=>rows.reduce((a,d)=>a+paise(d[k]),0);
    const rev=v.rchrg==='Y';   // reverse charge: tax is not billed to the party
    const entry=(ledger,amt,extra)=>({ledgername:ledger,isdeemedpositive:amt<0,islastdeemedpositive:amt<0,amount:(amt/100).toFixed(2),vatexpamount:(amt/100).toFixed(2),...extra});
    const total=paise(v.val);
    const lines=[entry(name,-total,{ispartyledger:true,billallocations:[{name:v.inum,billtype:'New Ref',amount:(-total/100).toFixed(2)}]})];
    for(const d of rows)lines.push(entry(led.sales,paise(d.txval),{gstovrdntaxability:'Taxable',ratedetails:[['CGST',d.rt/2],['SGST/UTGST',d.rt/2],['IGST',d.rt]].map(([h,r])=>({gstratedutyhead:h,gstratevaluationtype:'Based on Value',gstrate:' '+r}))}));
    let used=sum('txval');
    if(!rev)for(const [k,l] of [['camt','cgst'],['samt','sgst'],['iamt','igst'],['csamt','cess']]){const t=sum(k);if(t){lines.push(entry(led[l],t));used+=t}}
    if(total!==used)lines.push(entry(led.round,total-used));
    out.push({metadata:{type:'Voucher',vchtype:'Sales',action:'Create',objview:'Accounting Voucher View'},
      date:ymd,effectivedate:ymd,vouchertypename:'Sales',vouchernumber:v.inum,
      partyname:name,partyledgername:name,basicbuyername:name,partymailingname:name,
      partygstin:p.ctin,gstregistrationtype:'Regular',countryofresidence:'India',
      statename:STATES[p.ctin.slice(0,2)]||'',placeofsupply:STATES[v.pos]||'',cmpgststate:STATES[gstin.slice(0,2)]||'',
      persistedview:'Accounting Voucher View',vchentrymode:'As Voucher',isreversechargeapplicable:rev,
      allledgerentries:lines});
  }
  return out;
}
$('tdl').onclick=()=>{
  $('msg').textContent='';
  const missing=ctins().filter(c=>!parties[c]);
  if(missing.length)return msg('Enter the party ledger name for: '+missing.join(', '));
  if(LEDGERS.some(([k])=>!led[k]))return msg('Please fill in all ledger names.');
  const list=vouchers();
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([JSON.stringify({tallymessage:list},null,1).replace(/\n/g,'\r\n')],{type:'application/json'}));
  a.download=`Tally Sales ${gstin} FY ${$('fy').selectedOptions[0].text}.json`;a.click();
  msg(`Tally JSON downloaded with ${list.length} sales vouchers.`,'good');
};
$('fy').onchange=draw;
$('clr').onclick=()=>{data={};gstin=null;$('msg').textContent='';draw()};

/* ---------- JSON -> rows ---------- */
const A=x=>Array.isArray(x)?x:[];
const num=x=>Number(x)||0;
const date=s=>{const m=/^(\d\d)-(\d\d)-(\d{4})$/.exec(s||'');return m?new Date(Date.UTC(+m[3],m[2]-1,+m[1])):(s||'')};
const tax=d=>({'Taxable Value':num(d.txval),'IGST':num(d.iamt),'CGST':num(d.camt),'SGST':num(d.samt),'Cess':num(d.csamt)});
const items=x=>A(x.itms).map(i=>i.itm_det||i);
const ORDER=['B2B','B2B Amendment','B2C Large','B2C Large Amendment','B2C Small','B2C Small Amendment','Credit Debit Note (Regd)','CDN Regd Amendment','Credit Debit Note (Unreg)','CDN Unreg Amendment','Exports','Export Amendment','Advance Received','Advance Received Amend','Advance Adjusted','Advance Adjusted Amend','Nil Exempt NonGST','HSN B2B','HSN B2C','HSN Summary','Documents Issued','E-Commerce'];

function build(){
  const S={},net={};
  const put=(sheet,row)=>(S[sheet]=S[sheet]||[]).push(row);
  Object.keys(data).map(Number).sort((a,b)=>a-b).forEach(i=>{
    const M={Month:label(i)};
    const t=net[i]={Month:label(i),'Taxable Value':0,IGST:0,CGST:0,SGST:0,Cess:0};
    const count=(r,sign=1)=>{for(const k of ['Taxable Value','IGST','CGST','SGST','Cess'])t[k]+=sign*r[k]};
    for(const j of data[i].jsons){
      for(const [key,name,am] of [['b2b','B2B'],['b2ba','B2B Amendment',1]])
        for(const p of A(j[key]))for(const v of A(p.inv))for(const d of items(v)){
          const r={...M,'Customer GSTIN':p.ctin,...(am&&{'Original Invoice No':v.oinum,'Original Date':date(v.oidt)}),'Invoice No':v.inum,'Invoice Date':date(v.idt),'Invoice Value':num(v.val),'Place of Supply':v.pos,'Reverse Charge':v.rchrg,'Invoice Type':v.inv_typ,'Rate %':num(d.rt),...tax(d)};
          put(name,r);if(!am)count(r);
        }
      for(const [key,name,am] of [['b2cl','B2C Large'],['b2cla','B2C Large Amendment',1]])
        for(const p of A(j[key]))for(const v of A(p.inv))for(const d of items(v)){
          const r={...M,...(am&&{'Original Invoice No':v.oinum,'Original Date':date(v.oidt)}),'Invoice No':v.inum,'Invoice Date':date(v.idt),'Invoice Value':num(v.val),'Place of Supply':p.pos,'E-Com GSTIN':v.etin||'','Rate %':num(d.rt),...tax(d)};
          put(name,r);if(!am)count(r);
        }
      for(const x of A(j.b2cs)){const r={...M,'Supply Type':x.sply_ty,Type:x.typ,'Place of Supply':x.pos,'E-Com GSTIN':x.etin||'','Rate %':num(x.rt),...tax(x)};put('B2C Small',r);count(r)}
      for(const x of A(j.b2csa))for(const d of items(x))put('B2C Small Amendment',{...M,'Original Month':x.omon,'Supply Type':x.sply_ty,Type:x.typ,'Place of Supply':x.pos,'Rate %':num(d.rt),...tax(d)});
      for(const [key,name,am] of [['cdnr','Credit Debit Note (Regd)'],['cdnra','CDN Regd Amendment',1]])
        for(const p of A(j[key]))for(const v of A(p.nt))for(const d of items(v)){
          const r={...M,'Customer GSTIN':p.ctin,...(am&&{'Original Note No':v.ont_num,'Original Date':date(v.ont_dt)}),'Note Type':v.ntty==='C'?'Credit':'Debit','Note No':v.nt_num,'Note Date':date(v.nt_dt),'Note Value':num(v.val),'Place of Supply':v.pos,'Reverse Charge':v.rchrg,'Rate %':num(d.rt),...tax(d)};
          put(name,r);if(!am)count(r,v.ntty==='C'?-1:1);
        }
      for(const [key,name,am] of [['cdnur','Credit Debit Note (Unreg)'],['cdnura','CDN Unreg Amendment',1]])
        for(const v of A(j[key]))for(const d of items(v)){
          const r={...M,...(am&&{'Original Note No':v.ont_num,'Original Date':date(v.ont_dt)}),Type:v.typ,'Note Type':v.ntty==='C'?'Credit':'Debit','Note No':v.nt_num,'Note Date':date(v.nt_dt),'Note Value':num(v.val),'Place of Supply':v.pos||'','Rate %':num(d.rt),...tax(d)};
          put(name,r);if(!am)count(r,v.ntty==='C'?-1:1);
        }
      for(const [key,name,am] of [['exp','Exports'],['expa','Export Amendment',1]])
        for(const p of A(j[key]))for(const v of A(p.inv))for(const d of items(v)){
          const r={...M,'Export Type':p.exp_typ,...(am&&{'Original Invoice No':v.oinum,'Original Date':date(v.oidt)}),'Invoice No':v.inum,'Invoice Date':date(v.idt),'Invoice Value':num(v.val),'Port Code':v.sbpcode||'','Shipping Bill No':v.sbnum||'','Shipping Bill Date':date(v.sbdt),'Rate %':num(d.rt),...tax(d)};
          put(name,r);if(!am)count(r);
        }
      for(const [key,name] of [['at','Advance Received'],['ata','Advance Received Amend'],['txpd','Advance Adjusted'],['txpda','Advance Adjusted Amend']])
        for(const x of A(j[key]))for(const d of items(x))put(name,{...M,...(x.omon&&{'Original Month':x.omon}),'Place of Supply':x.pos,'Supply Type':x.sply_ty,'Rate %':num(d.rt),'Advance Amount':num(d.ad_amt),IGST:num(d.iamt),CGST:num(d.camt),SGST:num(d.samt),Cess:num(d.csamt)});
      for(const x of A(j.nil&&j.nil.inv))if(num(x.nil_amt)||num(x.expt_amt)||num(x.ngsup_amt))put('Nil Exempt NonGST',{...M,'Supply Type':x.sply_ty,'Nil Rated':num(x.nil_amt),Exempted:num(x.expt_amt),'Non GST':num(x.ngsup_amt)});
      const h=j.hsn||{};
      for(const [key,name] of [['hsn_b2b','HSN B2B'],['hsn_b2c','HSN B2C'],['data','HSN Summary']])
        for(const x of A(h[key]))put(name,{...M,'HSN/SAC':x.hsn_sc,Description:x.desc||x.user_desc||'',UQC:x.uqc,Quantity:num(x.qty),'Rate %':num(x.rt),...tax(x)});
      for(const g of A(j.doc_issue&&j.doc_issue.doc_det))for(const x of A(g.docs))put('Documents Issued',{...M,'Document Type':DOCS[g.doc_num-1]||g.doc_typ||g.doc_num,From:x.from,To:x.to,'Total':num(x.totnum),Cancelled:num(x.cancel),'Net Issued':num(x.net_issue)});
      for(const [k,v] of Object.entries(j.supeco||{}))for(const x of A(v))put('E-Commerce',{...M,Section:k,'E-Com GSTIN':x.etin,'Supply Value':num(x.suppval),IGST:num(x.igst),CGST:num(x.cgst),SGST:num(x.sgst),Cess:num(x.cess)});
    }
  });
  return {S,net:Object.values(net)};
}
const DOCS=['Invoices for outward supply','Invoices for inward supply from unregistered person','Revised Invoice','Debit Note','Credit Note','Receipt Voucher','Payment Voucher','Refund Voucher','Delivery Challan for job work','Delivery Challan for supply on approval','Delivery Challan for liquid gas','Delivery Challan - others'];

/* ---------- rows -> Excel ---------- */
const MONEY=/Value|IGST|CGST|SGST|Cess|Amount|Nil Rated|Exempted|Non GST/;
const NOSUM=/Rate|Invoice Value|Note Value/;
function sheet(wb,name,rows){
  const ws=wb.addWorksheet(name,{views:[{state:'frozen',ySplit:3}]});
  const cols=[...new Set(rows.flatMap(Object.keys))];
  ws.addRow([`${name}  |  GSTIN: ${gstin}  |  FY ${$('fy').selectedOptions[0].text}`]).font={bold:true,size:13};
  ws.addRow([]);
  const border={top:{style:'thin'},left:{style:'thin'},bottom:{style:'thin'},right:{style:'thin'}};
  ws.addRow(cols).eachCell(c=>{c.font={bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF1F4E78'}};c.alignment={horizontal:'center',vertical:'middle',wrapText:true};c.border=border});
  for(const r of rows)ws.addRow(cols.map(k=>r[k]??''));
  const last=ws.rowCount;
  const total=ws.addRow([]);
  cols.forEach((k,i)=>{
    const col=ws.getColumn(i+1),L=col.letter;
    const money=MONEY.test(k);
    if(money)col.numFmt='#,##0.00';
    if(/Date/.test(k))col.numFmt='dd-mm-yyyy';
    col.width=Math.min(45,Math.max(k.length+3,...rows.map(r=>r[k] instanceof Date?12:String(r[k]??'').length+3)));
    if(i===0)total.getCell(1).value='TOTAL';
    else if((money&&!NOSUM.test(k))||/^(Quantity|Total|Cancelled|Net Issued)$/.test(k))
      total.getCell(i+1).value={formula:`SUM(${L}4:${L}${last})`,result:Math.round(rows.reduce((a,r)=>a+num(r[k]),0)*100)/100};
  });
  for(let n=4;n<=total.number;n++)for(let i=1;i<=cols.length;i++)ws.getCell(n,i).border=border;
  total.font={bold:true};
  for(let i=1;i<=cols.length;i++)total.getCell(i).fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFDDEBF7'}};
  ws.autoFilter={from:{row:3,column:1},to:{row:last,column:cols.length}};
  ws.pageSetup={orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,paperSize:9};
}
$('go').onclick=async()=>{
  try{
    $('msg').textContent='';
    const {S,net}=build();
    if(!Object.keys(S).length)return msg('No details found in the uploaded files (NIL return).');
    const wb=new ExcelJS.Workbook();
    if(net.some(r=>Object.values(r).some(v=>typeof v==='number'&&v)))sheet(wb,'Summary',net);
    for(const n of ORDER)if(S[n])sheet(wb,n,S[n]);
    const buf=await wb.xlsx.writeBuffer();
    const a=document.createElement('a');
    a.href=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
    a.download=`GSTR1 ${gstin} FY ${$('fy').selectedOptions[0].text}.xlsx`;a.click();
    const miss=MN.map((_,i)=>i).filter(i=>!data[i]).map(i=>label(i));
    msg('Excel downloaded successfully.'+(miss.length?' Months not uploaded: '+miss.join(', '):''),'good');
  }catch(e){msg('Unable to create the Excel file: '+e.message)}
};
draw();
}
