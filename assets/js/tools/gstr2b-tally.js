/* GSTR-2B (Excel / JSON, several months) -> Tally XML. Runs entirely in the browser. */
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
await lib("JSZip", "jszip.min.js");
root.innerHTML = `<div class="j2x-bar">
  <label class="btn btn-sm btn-j2x-select mb-0"><i class="fa-solid fa-folder-open me-1"></i>Select GSTR-2B Files<input id="g2b-f" type="file" accept=".xlsx,.json" multiple hidden></label>
  <label class="btn btn-sm btn-j2x-clear mb-0">Upload Tally Party List<input id="g2b-pl" type="file" accept=".xml,.xlsx,.csv" hidden></label>
  <span class="small text-muted-soft">You can select several months together.</span>
</div>
<label class="d-flex align-items-center gap-2 small mb-2">Voucher date
  <select id="g2b-dm" class="form-select form-select-sm w-auto"><option value="2b">As per GSTR-2B month</option><option value="bill">As per bill date</option></select></label>
<label class="d-flex align-items-center gap-2 small mb-2"><input type="checkbox" id="g2b-rnd" checked>Round off invoice total to the nearest rupee</label>
<div id="g2b-files" class="g2b-files"></div>
<div id="g2b-msg" class="g2b-msg" role="status"></div>
<div class="j2x-tally"><details><summary>Ledger settings</summary><div class="j2x-fields mt-3" id="g2b-cfg"></div></details></div>
<div class="j2x-tally"><h5 class="font-display">Review Invoices</h5>
  <div class="small text-muted-soft">Highlighted rows are reverse charge (RCM) or ITC not available. ITC not available rows are not selected by default. RCM rows use the separate RCM ledgers.</div>
  <div class="g2b-scroll"><table id="g2b-t"></table></div></div>
<div class="j2x-tally d-flex gap-2 flex-wrap">
  <button type="button" id="g2b-m" class="btn btn-sm btn-j2x-clear" disabled>Download Ledger Masters</button>
  <button type="button" id="g2b-v" class="btn btn-sm btn-j2x-select" disabled>Download Purchase Vouchers</button>
</div>`;

const $=id=>root.querySelector('#g2b-'+id);
const CFG={co:['Tally company name (blank = current)',''],pur:['Purchase ledger ({rate} adds the tax rate)','Purchase'],cg:['CGST ledger','Input CGST'],sg:['SGST ledger','Input SGST'],ig:['IGST ledger','Input IGST'],cs:['Cess ledger','Input Cess'],rcg:['RCM input CGST ledger','CGST RCM Input'],rsg:['RCM input SGST ledger','SGST RCM Input'],rig:['RCM input IGST ledger','IGST RCM Input'],rcs:['RCM input Cess ledger','Cess RCM Input'],pcg:['RCM CGST payable ledger','CGST RCM Payable'],psg:['RCM SGST payable ledger','SGST RCM Payable'],pig:['RCM IGST payable ledger','IGST RCM Payable'],pcs:['RCM Cess payable ledger','Cess RCM Payable'],ro:['Round off ledger','Round Off'],ot:['Other charges ledger (difference over ₹1)','Other Charges']};
const store={get(k){try{return localStorage.getItem('2b_'+k)}catch(e){return null}},set(k,v){try{localStorage.setItem('2b_'+k,v)}catch(e){}}};
for(const k in CFG){const l=document.createElement('label');l.textContent=CFG[k][0];const i=document.createElement('input');i.id='g2b-'+k;i.className='form-control form-control-sm';i.value=store.get(k)??CFG[k][1];i.onchange=()=>store.set(k,i.value);l.append(i);$('cfg').append(l)}
let docs=[],files=[],names={},party={};
try{party=JSON.parse(store.get('party'))||{}}catch(e){}
const GS=/^\d{2}[A-Z0-9]{13}$/;
async function readParty(f){
 const out={},put=(g,n)=>{g=String(g||'').trim().toUpperCase();n=String(n||'').trim();if(GS.test(g)&&n)(out[g]=out[g]||new Set()).add(n)};
 if(/xml$/i.test(f.name)){
  const b=new Uint8Array(await f.arrayBuffer());
  let x=new TextDecoder(b[0]==255&&b[1]==254||b[1]==0?'utf-16le':'utf-8').decode(b);
  x=x.replace(/&#(x0*[0-8bcef]|x0*1[0-9a-f]|0*[0-8]|0*1[124-9]|0*2\d|0*3[01]);/gi,'').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g,'').replace(/<(\/?)UDF:/g,'<$1UDF_').replace(/ UDF:/g,' UDF_');
  const d=new DOMParser().parseFromString(x,'application/xml');
  if(d.getElementsByTagName('parsererror').length)throw Error('The XML file is not valid');
  for(const l of d.getElementsByTagName('LEDGER'))for(const t of ['PARTYGSTIN','GSTIN'])for(const e of l.getElementsByTagName(t))put(e.textContent,l.getAttribute('NAME')||l.getElementsByTagName('NAME')[0]?.textContent);
 }else{
  let sheets;
  if(/csv$/i.test(f.name))sheets=[(await f.text()).split(/\r?\n/).map(l=>(l.match(/("(?:[^"]|"")*"|[^,]*)(,|$)/g)||[]).map(c=>c.replace(/,$/,'').replace(/^"|"$/g,'').replace(/""/g,'"')))];
  else sheets=await sheetsOf(f);
  for(const rows of sheets){
   let col=-1;
   for(const r of rows){
    const c=Array.from(r,v=>String(v??'').trim()),g=c.find(v=>GS.test(v.toUpperCase()));
    if(!g){const i=c.findIndex(v=>/name|ledger|particular|party/i.test(v)&&!/gst/i.test(v));if(i>=0)col=i;continue}
    put(g,col>=0?c[col]:c.find(v=>v!==g&&/[a-z]{2}/i.test(v)));
   }
  }
 }
 return out;
}
$('pl').onchange=async e=>{
 const f=e.target.files[0];if(!f)return;
 try{
  const o=await readParty(f),keys=Object.keys(o);
  if(!keys.length)throw Error('No parties with a GSTIN were found');
  party={};const dup=[];
  for(const g of keys){const n=[...o[g]];party[g]=n[0];if(n.length>1)dup.push(g+': '+n.join(' | '))}
  store.set('party',JSON.stringify(party));apply();
  $('msg').className='g2b-msg';$('msg').textContent=keys.length+' parties loaded. '+status()+(dup.length?'\nThese GSTINs have more than one ledger. Please check the selected name:\n'+dup.join('\n'):'');
 }catch(err){$('msg').textContent='Could not read the party list: '+err.message}
 e.target.value='';
};
function apply(){docs.forEach(d=>names[d.gstin]=party[d.gstin]||store.get(d.gstin)||String(d.name||d.gstin).replace(/\s+/g,' ').trim());draw()}
const status=()=>{const g=[...new Set(docs.map(d=>d.gstin))],m=g.filter(x=>party[x]).length;return docs.length?`${m} suppliers matched, ${g.length-m} not found in the party list.`:'Now select your GSTR-2B file.'};
async function sheetsOf(file){
 const z=await JSZip.loadAsync(file),xml=async p=>new DOMParser().parseFromString(await z.file(p).async('string'),'application/xml');
 const tags=(d,n)=>[...d.getElementsByTagNameNS('*',n)];
 const ss=z.file('xl/sharedStrings.xml')?tags(await xml('xl/sharedStrings.xml'),'si').map(s=>tags(s,'t').map(t=>t.textContent).join('')):[];
 const rel={};tags(await xml('xl/_rels/workbook.xml.rels'),'Relationship').forEach(r=>rel[r.getAttribute('Id')]=r.getAttribute('Target').replace(/^\/?(xl\/)?/,'xl/'));
 const out=[];
 for(const s of tags(await xml('xl/workbook.xml'),'sheet')){
  const rows=tags(await xml(rel[s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')]),'row').map(r=>{const a=[];for(const c of tags(r,'c')){let i=0;for(const ch of c.getAttribute('r').replace(/\d/g,''))i=i*26+ch.charCodeAt(0)-64;const t=c.getAttribute('t');let v=t=='inlineStr'?tags(c,'t').map(x=>x.textContent).join(''):tags(c,'v')[0]?.textContent??'';if(t=='s')v=ss[+v];a[i-1]=v}return a});
  rows.sheet=s.getAttribute('name');out.push(rows);
 }
 return out;
}
const num=x=>Number(String(x??'').replace(/,/g,''))||0;
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
function ymd(s){s=String(s).trim();if(/^\d+(\.\d+)?$/.test(s))return new Date(Date.UTC(1899,11,30)+s*864e5).toISOString().slice(0,10).replace(/-/g,'');const p=s.split(/[-\/]/);return p.length==3?p[2]+p[1].padStart(2,'0')+p[0].padStart(2,'0'):''}
function add(o){o.off=o.noitc;o.sel=!o.off;parsed.push(o)}
let parsed=[];
async function readXlsx(file){
 const skipped=[];
 for(const rows of await sheetsOf(file)){
  const name=rows.sheet;
  const isG=x=>/^\d{2}[A-Z0-9]{13}$/.test(String(x||'').trim());
  if(name=='B2B')rows.filter(r=>isG(r[0])).forEach(r=>add({gstin:r[0].trim(),name:r[1],no:r[2],date:ymd(r[4]),val:num(r[5]),rcm:r[7]=='Yes',tx:num(r[8]),ig:num(r[9]),cg:num(r[10]),sg:num(r[11]),cs:num(r[12]),noitc:r[15]=='No',kind:'INV'}));
  else if(name=='B2B-CDNR')rows.filter(r=>isG(r[0])).forEach(r=>add({gstin:r[0].trim(),name:r[1],no:r[2],date:ymd(r[5]),val:num(r[6]),rcm:r[8]=='Yes',tx:num(r[9]),ig:num(r[10]),cg:num(r[11]),sg:num(r[12]),cs:num(r[13]),noitc:r[22]=='No',kind:/credit/i.test(r[3])?'CN':'DN'}));
  else if(['B2BA','B2B-CDNRA','IMPG','IMPGSEZ','ISD','ECO'].includes(name)&&rows.slice(6).some(r=>r.some(x=>/\d/.test(x||''))))skipped.push(name);
 }
 return skipped;
}
function readJson(j){
 const d=(j.data||j).docdata;if(!d)throw Error('This is not a GSTR-2B JSON file');
 const t=(x,k)=>x[k]!=null?num(x[k]):(x.items||[]).reduce((a,i)=>a+num(i[k]),0);
 const one=(p,x,no,kind)=>add({gstin:p.ctin,name:p.trdnm,no,date:ymd(x.dt),val:num(x.val),rcm:x.rev=='Y',noitc:x.itcavl=='N',tx:t(x,'txval'),ig:t(x,'igst'),cg:t(x,'cgst'),sg:t(x,'sgst'),cs:t(x,'cess'),kind});
 (d.b2b||[]).forEach(p=>p.inv.forEach(x=>one(p,x,x.inum,'INV')));
 (d.cdnr||[]).forEach(p=>p.nt.forEach(x=>one(p,x,x.ntnum,x.typ=='C'?'CN':'DN')));
 return ['b2ba','cdnra','impg','impgsez','isd','eco'].filter(k=>d[k]?.length);
}
const MON=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const month=p=>/^(0[1-9]|1[0-2])\d{4}$/.test(p)?MON[+p.slice(0,2)-1]+' '+p.slice(2):'';
const key=d=>[d.gstin,d.kind,String(d.no).toUpperCase(),d.date.slice(0,4)].join('|');
const say=(t,bad)=>{$('msg').textContent=t;$('msg').className='g2b-msg'+(bad?' err':'')};
async function addFiles(list){
  const notes=[];let failed=false;
  for(const f of list){
    try{
      parsed=[];
      let period,own,sk;
      if(/json$/i.test(f.name)){
        const j=JSON.parse((await f.text()).replace(/^\uFEFF/,''));sk=readJson(j);
        period=(j.data||j).rtnprd||'';own=(j.data||j).gstin||'';
      }else if(/xlsx$/i.test(f.name)){
        sk=await readXlsx(f);
        const m=/(?:^|[^0-9])((?:0[1-9]|1[0-2])20\d\d)_(\d{2}[A-Z0-9]{13})/i.exec(f.name)||[];
        period=m[1]||'';own=(m[2]||'').toUpperCase();
      }else throw Error('Select a GSTR-2B Excel or JSON file');
      const label=month(period)||f.name;
      if(!parsed.length&&!sk.length)throw Error('No GSTR-2B invoices were found in this file');
      if(files.some(x=>x.name===f.name||(period&&x.period===period)))throw Error(label+' is already loaded. Remove it first to replace it.');
      const other=files.find(x=>x.own&&own&&x.own!==own);
      if(other)throw Error('GSTIN mismatch. This file belongs to '+own+'; earlier files belong to '+other.own+'.');
      const seen=new Set(docs.map(key));
      const fresh=parsed.filter(d=>!seen.has(key(d)));
      const id=Symbol();fresh.forEach(d=>{d.file=id;d.month=month(period);d.period=month(period)?period:''});
      docs.push(...fresh);files.push({id,name:f.name,period,own,count:fresh.length});
      if(fresh.length<parsed.length)notes.push(label+': '+(parsed.length-fresh.length)+' duplicate document(s) skipped.');
      if(sk.length)notes.push(label+': not converted, please enter manually: '+sk.join(', '));
    }catch(err){failed=true;notes.push(f.name+': '+err.message)}
  }
  docs.sort((a,b)=>a.date.localeCompare(b.date));
  apply();
  say([docs.length?docs.length+' documents from '+files.length+' file(s). '+(Object.keys(party).length?status():''):'',...notes].filter(Boolean).join('\n'),failed);
}
$('f').onchange=e=>{const l=[...e.target.files];e.target.value='';addFiles(l)};
function chips(){
  $('files').textContent='';
  for(const f of files){
    const c=document.createElement('span');c.className='g2b-chip';c.textContent=(month(f.period)||f.name)+' · '+f.count;c.title=f.name;
    const x=document.createElement('button');x.type='button';x.textContent='×';x.setAttribute('aria-label','Remove '+f.name);
    x.onclick=()=>{files=files.filter(y=>y!==f);docs=docs.filter(d=>d.file!==f.id);draw();say(docs.length+' documents from '+files.length+' file(s).')};
    c.append(x);$('files').append(c);
  }
}
// Bill from an earlier month is entered on the 1st of its GSTR-2B month
const vdate=d=>{
  if($('dm').value!=='2b'||!d.period||!d.date)return d.date;
  const m=d.period.slice(2)+d.period.slice(0,2);
  return d.date.slice(0,6)===m?d.date:m+'01';
};
$('dm').onchange=()=>draw();
const dmy=x=>x.replace(/(....)(..)(..)/,'$3-$2-$1');
function draw(){
 $('t').innerHTML='<tr><th><input type="checkbox" data-all aria-label="Select all"></th><th>Month</th><th>Party ledger name in Tally</th><th>GSTIN</th><th>Type</th><th>Bill no</th><th>Bill date</th><th>Voucher date</th><th>Taxable</th><th>Tax</th><th>Total</th></tr>'+docs.map((d,i)=>`<tr class="${d.off||d.rcm?'w':''}"><td><input type="checkbox" data-i="${i}" ${d.sel?'checked':''}></td><td>${d.month}</td><td><input class="p" data-g="${d.gstin}" value="${esc(names[d.gstin])}"></td><td>${d.gstin}${party[d.gstin]?' ✔':''}</td><td>${d.kind}${d.rcm?' RCM':''}</td><td>${esc(d.no)}</td><td>${dmy(d.date)}</td><td>${dmy(vdate(d))}</td><td class="n">${d.tx.toFixed(2)}</td><td class="n">${(d.ig+d.cg+d.sg+d.cs).toFixed(2)}</td><td class="n">${d.val.toFixed(2)}</td></tr>`).join('');
 $('m').disabled=$('v').disabled=!docs.length;chips();
}
$('t').onchange=e=>{if(e.target.dataset.i!=null){docs[e.target.dataset.i].sel=e.target.checked;return}if(e.target.dataset.all!=null){docs.forEach(d=>d.sel=e.target.checked&&!d.off);draw();return}const g=e.target.dataset.g;if(!g)return;names[g]=e.target.value.trim();if(party[g]){party[g]=names[g];store.set('party',JSON.stringify(party))}store.set(g,names[g]);root.querySelectorAll(`[data-g="${g}"]`).forEach(x=>x.value=names[g])};
const sel=()=>docs.filter(d=>d.sel);
const rate=d=>{if(!d.tx)return 0;const r=(d.ig+d.cg+d.sg)/d.tx*100;return [0,.25,3,5,12,18,28,40].find(s=>Math.abs(s-r)<.1)??'Mixed'};
// Some suppliers show the RCM invoice value with tax, some without
function supplierPaise(d){
  const p=billPaise(d);
  return $('rnd').checked?Math.round(p/100)*100:p;
}
function billPaise(d){
  const val=Math.round(d.val*100);
  if(!d.rcm)return val;
  const tax=['cg','sg','ig','cs'].reduce((a,k)=>a+Math.round(d[k]*100),0);
  return Math.abs(val-Math.round(d.tx*100)-tax)<=100?val-tax:val;
}
function lines(d){
 const P=Math.round,l=[[$('pur').value.replace('{rate}',rate(d)),P(d.tx*100)]];
 // reverse charge: tax is paid by us, so the supplier is credited without it
  for(const k of ['cg','sg','ig','cs'])if(d[k])l.push([$(d.rcm?'r'+k:k).value,P(d[k]*100)]);
  // RCM input tax is balanced by the payable lines, so it is not part of the supplier amount
 const own=d.rcm?[l[0]]:l;
 const diff=supplierPaise(d)-own.reduce((a,x)=>a+x[1],0);
  if(diff)l.push([$(Math.abs(diff)<=100?'ro':'ot').value,diff]);
  if(d.rcm)for(const k of ['cg','sg','ig','cs'])if(d[k])l.push([$('p'+k).value,-P(d[k]*100),'payable']);
 return l;
}
function save(report,body,file){
 const co=$('co').value.trim();
 const x=`<?xml version="1.0" encoding="UTF-8"?><ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>${report}</REPORTNAME>${co?`<STATICVARIABLES><SVCURRENTCOMPANY>${esc(co)}</SVCURRENTCOMPANY></STATICVARIABLES>`:''}</REQUESTDESC><REQUESTDATA>${body}</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>`;
 const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([x],{type:'text/xml'}));a.download=file;a.click();
}
const msgw=x=>`<TALLYMESSAGE xmlns:UDF="TallyUDF">${x}</TALLYMESSAGE>`;
$('m').onclick=()=>{
  if(!sel().length)return say('Select at least one invoice.',true);
 const L=new Map();
 for(const d of sel()){
  if(!party[d.gstin])L.set(names[d.gstin],['Sundry Creditors',`<ISBILLWISEON>Yes</ISBILLWISEON><PARTYGSTIN>${d.gstin}</PARTYGSTIN><GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE><COUNTRYOFRESIDENCE>India</COUNTRYOFRESIDENCE>`]);
  lines(d).forEach(([n])=>{const tax=['cg','sg','ig','cs'].some(k=>[k,'r'+k,'p'+k].some(id=>$(id).value==n));L.set(n,[tax?'Duties &amp; Taxes':n==$('ro').value||n==$('ot').value?'Indirect Expenses':'Purchase Accounts',''])});
 }
 save('All Masters',[...L].map(([n,[g,extra]])=>msgw(`<LEDGER NAME="${esc(n)}" ACTION="Create"><NAME.LIST><NAME>${esc(n)}</NAME></NAME.LIST><PARENT>${g}</PARENT>${extra}</LEDGER>`)).join(''),'tally_ledgers.xml');
};
$('v').onclick=()=>{
 const list=sel();if(!list.length)return say('Select at least one invoice.',true);
  const bad=list.filter(d=>!d.date||!names[d.gstin]);
 if(bad.length)return say('Missing date or party name for: '+bad.map(d=>d.no).join(', '),true);
 save('Vouchers',list.map(d=>{
  const cn=d.kind=='CN',type=cn?'Debit Note':'Purchase',party=esc(names[d.gstin]),amt=supplierPaise(d);
  const entry=(n,p,debit,isParty)=>{const a=((debit?-p:p)/100).toFixed(2);return `<ALLLEDGERENTRIES.LIST><LEDGERNAME>${n}</LEDGERNAME><ISDEEMEDPOSITIVE>${debit?'Yes':'No'}</ISDEEMEDPOSITIVE><ISPARTYLEDGER>${isParty?'Yes':'No'}</ISPARTYLEDGER><AMOUNT>${a}</AMOUNT>${isParty?`<BILLALLOCATIONS.LIST><NAME>${esc(d.no)}</NAME><BILLTYPE>${cn?'Agst Ref':'New Ref'}</BILLTYPE><AMOUNT>${a}</AMOUNT></BILLALLOCATIONS.LIST>`:''}</ALLLEDGERENTRIES.LIST>`};
  return msgw(`<VOUCHER VCHTYPE="${type}" ACTION="Create" OBJVIEW="Accounting Voucher View"><DATE>${vdate(d)}</DATE><EFFECTIVEDATE>${vdate(d)}</EFFECTIVEDATE><VOUCHERTYPENAME>${type}</VOUCHERTYPENAME><REFERENCE>${esc(d.no)}</REFERENCE><REFERENCEDATE>${d.date}</REFERENCEDATE><PARTYLEDGERNAME>${party}</PARTYLEDGERNAME><PARTYGSTIN>${d.gstin}</PARTYGSTIN><PERSISTEDVIEW>Accounting Voucher View</PERSISTEDVIEW><NARRATION>GSTR-2B ${esc(d.no)}</NARRATION>`+entry(party,amt,cn,true)+lines(d).map(([n,p,t])=>p<0?entry(esc(n),-p,cn,false):entry(esc(n),p,!cn,false)).join('')+'</VOUCHER>');
 }).join(''),'tally_purchase.xml');
};

draw();
}
