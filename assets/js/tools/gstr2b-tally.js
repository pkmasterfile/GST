/* GSTR-2B (Excel / JSON) -> Tally purchase XML. Runs entirely in the browser. */
function loadZip() {
  if (window.JSZip) return Promise.resolve();
  return new Promise((ok, fail) => {
    const s = document.createElement("script");
    s.src = new URL("../../vendor/jszip.min.js", import.meta.url).href;
    s.onload = ok;
    s.onerror = () => { s.remove(); fail(new Error("JSZip failed to load")); };
    document.head.append(s);
  });
}

export async function mount(root) {
await loadZip();
root.innerHTML = `<details class="j2x-bar"><summary>Ledger settings</summary><div class="g2b-cfg" id="g2b-cfg"></div></details>
<div class="j2x-bar">
 <label class="btn btn-sm btn-j2x-select mb-0"><i class="fa-solid fa-folder-open me-1"></i>Select GSTR-2B file<input id="g2b-f" type="file" accept=".xlsx,.json" hidden></label>
 <label class="btn btn-sm btn-j2x-clear mb-0"><i class="fa-solid fa-users me-1"></i>Upload Tally party list<input id="g2b-pl" type="file" accept=".xml,.xlsx,.csv" hidden></label>
 <button type="button" id="g2b-m" class="btn btn-sm btn-j2x-clear" disabled>Download ledger masters</button>
 <button type="button" id="g2b-v" class="btn btn-sm btn-j2x-excel" disabled>Download purchase vouchers</button>
</div>
<div id="g2b-msg" class="g2b-msg" role="status"></div>
<p class="small opacity-75">Highlighted rows (reverse charge or ITC not available) are not selected by default.</p>
<div class="g2b-scroll"><table id="g2b-t"></table></div>`;

const $=id=>root.querySelector('#g2b-'+id);
const CFG={co:['Tally company name (blank = current)',''],pur:['Purchase ledger ({rate} adds the tax rate)','Purchase'],cg:['CGST ledger','Input CGST'],sg:['SGST ledger','Input SGST'],ig:['IGST ledger','Input IGST'],cs:['Cess ledger','Input Cess'],ro:['Round off ledger','Round Off'],ot:['Other charges ledger (difference over ₹1)','Other Charges']};
const store={get(k){try{return localStorage.getItem('2b_'+k)}catch(e){return null}},set(k,v){try{localStorage.setItem('2b_'+k,v)}catch(e){}}};
for(const k in CFG){const l=document.createElement('label');l.textContent=CFG[k][0];const i=document.createElement('input');i.id='g2b-'+k;i.className='form-control form-control-sm';i.value=store.get(k)??CFG[k][1];i.onchange=()=>store.set(k,i.value);l.append(i);$('cfg').append(l)}
let docs=[],names={},party={};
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
  $('msg').textContent=keys.length+' parties loaded. '+status()+(dup.length?'\nThese GSTINs have more than one ledger. Please check the selected name:\n'+dup.join('\n'):'');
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
function add(o){o.off=o.rcm||o.noitc;docs.push(o)}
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
$('f').onchange=async e=>{
 const f=e.target.files[0];if(!f)return;docs=[];
 try{const sk=/json$/i.test(f.name)?readJson(JSON.parse(await f.text())):await readXlsx(f);
  names={};apply();$('msg').textContent=docs.length+' documents loaded. '+(Object.keys(party).length?status():'')+''+(sk.length?'\nNot converted, please enter manually: '+sk.join(', '):'');
 }catch(err){$('msg').textContent='Could not read the file: '+err.message;draw()}
 e.target.value='';
};
function draw(){
 $('t').innerHTML='<tr><th>✓</th><th>Party ledger name in Tally</th><th>GSTIN</th><th>Type</th><th>Bill no</th><th>Date</th><th>Taxable</th><th>Tax</th><th>Total</th></tr>'+docs.map((d,i)=>`<tr class="${d.off?'w':''}"><td><input type="checkbox" data-i="${i}" ${d.off?'':'checked'}></td><td><input class="p" data-g="${d.gstin}" value="${esc(names[d.gstin])}"></td><td>${d.gstin}${party[d.gstin]?' ✔':''}</td><td>${d.kind}${d.rcm?' RCM':''}</td><td>${esc(d.no)}</td><td>${d.date.replace(/(....)(..)(..)/,'$3-$2-$1')}</td><td class="n">${d.tx.toFixed(2)}</td><td class="n">${(d.ig+d.cg+d.sg+d.cs).toFixed(2)}</td><td class="n">${d.val.toFixed(2)}</td></tr>`).join('');
 $('m').disabled=$('v').disabled=!docs.length;
}
$('t').onchange=e=>{const g=e.target.dataset.g;if(!g)return;names[g]=e.target.value.trim();if(party[g]){party[g]=names[g];store.set('party',JSON.stringify(party))}store.set(g,names[g]);root.querySelectorAll(`[data-g="${g}"]`).forEach(x=>x.value=names[g])};
const sel=()=>[...root.querySelectorAll('[data-i]:checked')].map(x=>docs[x.dataset.i]);
const rate=d=>{if(!d.tx)return 0;const r=(d.ig+d.cg+d.sg)/d.tx*100;return [0,.25,3,5,12,18,28,40].find(s=>Math.abs(s-r)<.1)??'Mixed'};
function lines(d){
 const P=Math.round,l=[[$('pur').value.replace('{rate}',rate(d)),P(d.tx*100)]];
 for(const k of ['cg','sg','ig','cs'])if(d[k])l.push([$(k).value,P(d[k]*100)]);
 const diff=P(d.val*100)-l.reduce((a,x)=>a+x[1],0);
 if(diff)l.push([$(Math.abs(diff)<=100?'ro':'ot').value,diff]);
 return l;
}
function save(report,body,file){
 const co=$('co').value.trim();
 const x=`<?xml version="1.0" encoding="UTF-8"?><ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>${report}</REPORTNAME>${co?`<STATICVARIABLES><SVCURRENTCOMPANY>${esc(co)}</SVCURRENTCOMPANY></STATICVARIABLES>`:''}</REQUESTDESC><REQUESTDATA>${body}</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>`;
 const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([x],{type:'text/xml'}));a.download=file;a.click();
}
const msgw=x=>`<TALLYMESSAGE xmlns:UDF="TallyUDF">${x}</TALLYMESSAGE>`;
$('m').onclick=()=>{
 const L=new Map();
 for(const d of sel()){
  if(!party[d.gstin])L.set(names[d.gstin],['Sundry Creditors',`<ISBILLWISEON>Yes</ISBILLWISEON><PARTYGSTIN>${d.gstin}</PARTYGSTIN><GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE><COUNTRYOFRESIDENCE>India</COUNTRYOFRESIDENCE>`]);
  lines(d).forEach(([n])=>{const tax=['cg','sg','ig','cs'].some(k=>$(k).value==n);L.set(n,[tax?'Duties &amp; Taxes':n==$('ro').value||n==$('ot').value?'Indirect Expenses':'Purchase Accounts',''])});
 }
 save('All Masters',[...L].map(([n,[g,extra]])=>msgw(`<LEDGER NAME="${esc(n)}" ACTION="Create"><NAME.LIST><NAME>${esc(n)}</NAME></NAME.LIST><PARENT>${g}</PARENT>${extra}</LEDGER>`)).join(''),'tally_ledgers.xml');
};
$('v').onclick=()=>{
 const list=sel(),bad=list.filter(d=>!d.date||!names[d.gstin]);
 if(bad.length){$('msg').textContent='Missing date or party name for: '+bad.map(d=>d.no).join(', ');return}
 save('Vouchers',list.map(d=>{
  const cn=d.kind=='CN',type=cn?'Debit Note':'Purchase',party=esc(names[d.gstin]),amt=Math.round(d.val*100);
  const entry=(n,p,debit,isParty)=>{const a=((debit?-p:p)/100).toFixed(2);return `<ALLLEDGERENTRIES.LIST><LEDGERNAME>${n}</LEDGERNAME><ISDEEMEDPOSITIVE>${debit?'Yes':'No'}</ISDEEMEDPOSITIVE><ISPARTYLEDGER>${isParty?'Yes':'No'}</ISPARTYLEDGER><AMOUNT>${a}</AMOUNT>${isParty?`<BILLALLOCATIONS.LIST><NAME>${esc(d.no)}</NAME><BILLTYPE>${cn?'Agst Ref':'New Ref'}</BILLTYPE><AMOUNT>${a}</AMOUNT></BILLALLOCATIONS.LIST>`:''}</ALLLEDGERENTRIES.LIST>`};
  return msgw(`<VOUCHER VCHTYPE="${type}" ACTION="Create" OBJVIEW="Accounting Voucher View"><DATE>${d.date}</DATE><EFFECTIVEDATE>${d.date}</EFFECTIVEDATE><VOUCHERTYPENAME>${type}</VOUCHERTYPENAME><REFERENCE>${esc(d.no)}</REFERENCE><REFERENCEDATE>${d.date}</REFERENCEDATE><PARTYLEDGERNAME>${party}</PARTYLEDGERNAME><PARTYGSTIN>${d.gstin}</PARTYGSTIN><PERSISTEDVIEW>Accounting Voucher View</PERSISTEDVIEW><NARRATION>GSTR-2B ${esc(d.no)}</NARRATION>`+entry(party,amt,cn,true)+lines(d).map(([n,p])=>entry(esc(n),p,!cn,false)).join('')+'</VOUCHER>');
 }).join(''),'tally_purchase.xml');
};
}
