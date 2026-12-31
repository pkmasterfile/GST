/* Excel -> GSTR-1 JSON, for parties that are not in this software. Runs entirely in the browser. */
function lib(global, file) {
  if (window[global]) return Promise.resolve();
  return new Promise((ok, fail) => {
    const s = document.createElement("script");
    s.src = new URL("../../vendor/" + file, import.meta.url).href;
    s.onload = ok;
    s.onerror = () => { s.remove(); fail(new Error("Unable to load " + file)); };
    document.head.append(s);
  });
}

export async function mount(root) {
await lib("ExcelJS", "exceljs.min.js");
root.classList.add("e2j");
root.innerHTML = `<div class="x-card x-bar">
  <label>Supplier GSTIN<input id="e2j-gstin" maxlength="15" size="18" autocomplete="off"></label>
  <label>Financial Year<select id="e2j-fy"></select></label>
  <label>Return Month<select id="e2j-month"></select></label>
  <button type="button" class="x-btn alt" id="e2j-tpl">Download Excel Template</button>
  <label class="x-btn">Upload Excel<input type="file" id="e2j-file" accept=".xlsx" hidden></label>
  <button type="button" class="x-btn green" id="e2j-go" disabled>Download JSON</button>
</div>
<div class="x-card">
  <div class="tabs"><div class="tabs" id="e2j-tabs" style="margin:0"></div><div class="totals" id="e2j-totals"></div></div>
  <p style="font-size:13px;margin:0 0 8px">Copy cells in Excel, click the first cell here and press Ctrl+V.</p>
  <div class="x-grid"><table id="e2j-grid"></table></div>
  <div class="tabs" style="margin:10px 0 0">
    <button type="button" class="x-btn alt" id="e2j-add">Add 10 Rows</button>
    <button type="button" class="x-btn alt" id="e2j-clear">Clear This Tab</button>
    <button type="button" class="x-btn green" id="e2j-fix">Apply Fix</button>
    <label style="flex-direction:row;align-items:center"><input type="checkbox" id="e2j-all" checked>Show all columns</label>
    <label style="flex-direction:row;align-items:center" id="e2j-autobox" hidden><input type="checkbox" id="e2j-auto" checked>Auto fill from bills</label>
  </div>
  <datalist id="e2j-names"></datalist>
</div>
<div id="e2j-msg"></div>
<div class="x-card" id="e2j-sumbox" hidden><table id="e2j-sum"></table></div>
<div class="x-card" id="e2j-issbox" hidden><div class="scroll"><table id="e2j-iss"></table></div></div>`;

const $=id=>document.getElementById('e2j-'+id);
const MN=['April','May','June','July','August','September','October','November','December','January','February','March'];
const STATES={"01": "Jammu & Kashmir", "02": "Himachal Pradesh", "03": "Punjab", "04": "Chandigarh", "05": "Uttarakhand", "06": "Haryana", "07": "Delhi", "08": "Rajasthan", "09": "Uttar Pradesh", "10": "Bihar", "11": "Sikkim", "12": "Arunachal Pradesh", "13": "Nagaland", "14": "Manipur", "15": "Mizoram", "16": "Tripura", "17": "Meghalaya", "18": "Assam", "19": "West Bengal", "20": "Jharkhand", "21": "Odisha", "22": "Chhattisgarh", "23": "Madhya Pradesh", "24": "Gujarat", "25": "Daman & Diu", "26": "Dadra & Nagar Haveli & Daman & Diu", "27": "Maharashtra", "29": "Karnataka", "30": "Goa", "31": "Lakshdweep", "32": "Kerala", "33": "Tamil Nadu", "34": "Puducherry", "35": "Andaman & Nicobar Islands", "36": "Telangana", "37": "Andhra Pradesh", "38": "Ladakh", "97": "Other Territory"};
const RATES=[0,0.1,0.25,1,1.5,3,5,6,7.5,12,18,28,40];
const UQC=["BAG-BAGS", "BAL-BALE", "BDL-BUNDLES", "BKL-BUCKLES", "BOU-BILLION OF UNITS", "BOX-BOX", "BTL-BOTTLES", "BUN-BUNCHES", "CAN-CANS", "CBM-CUBIC METERS", "CCM-CUBIC CENTIMETERS", "CMS-CENTIMETERS", "CTN-CARTONS", "DOZ-DOZENS", "DRM-DRUMS", "GGK-GREAT GROSS", "GMS-GRAMMES", "GRS-GROSS", "GYD-GROSS YARDS", "KGS-KILOGRAMS", "KLR-KILOLITRE", "KME-KILOMETRE", "LTR-LITRES", "MLT-MILILITRE", "MTR-METERS", "MTS-METRIC TON", "NOS-NUMBERS", "PAC-PACKS", "PCS-PIECES", "PRS-PAIRS", "QTL-QUINTAL", "ROL-ROLLS", "SET-SETS", "SQF-SQUARE FEET", "SQM-SQUARE METERS", "SQY-SQUARE YARDS", "TBS-TABLETS", "TGM-TEN GROSS", "THD-THOUSANDS", "TON-TONNES", "TUB-TUBES", "UGS-US GALLONS", "UNT-UNITS", "YDS-YARDS", "OTH-OTHERS", "NA"];
const INVTYPES=["Regular B2B", "SEZ supplies with payment", "SEZ supplies without payment", "Deemed Exp"];
const DOCS=["Invoices for outward supply", "Invoices for inward supply from unregistered person", "Revised Invoice", "Debit Note", "Credit Note", "Receipt Voucher", "Payment Voucher", "Refund Voucher", "Delivery Challan for job work", "Delivery Challan for supply on approval", "Delivery Challan in case of liquid gas", "Delivery Challan in case other than by way of supply (excluding at S no. 9 to 11)"];
const COLS={
 B2B:['Customer GSTIN','Customer Name','Invoice No','Invoice Date','Rate %','Taxable Value','Place of Supply','Reverse Charge','Invoice Type','Invoice Value','IGST','CGST','SGST','Cess'],
 B2CS:['Place of Supply','Rate %','Taxable Value','IGST','CGST','SGST','Cess'],
 CDNR:['Customer GSTIN','Customer Name','Note No','Note Date','Note Type','Rate %','Taxable Value','Place of Supply','Reverse Charge','Note Supply Type','Note Value','IGST','CGST','SGST','Cess'],
 HSN:['HSN/SAC','Supply Type','Description','UQC','Quantity','Rate %','Taxable Value','IGST','CGST','SGST','Cess'],
 DOCS:['Nature of Document','From','To','Total Number','Cancelled']
};
const ALIAS={
 gstin:['customergstin','gstin','partygstin','recipientgstin','buyergstin','gstinofrecipient','gstinuinofrecipient'],
 inum:['invoiceno','invoicenumber','billno','billnumber','invno','noteno','notenumber','creditnoteno'],
 idt:['invoicedate','billdate','invdate','notedate','date'],
 ntty:['notetype'],
 val:['invoicevalue','notevalue','totalvalue','total','totalamount','grandtotal'],
 pos:['placeofsupply','pos'],rchrg:['reversecharge','rcm'],
 ityp:['invoicetype','notesupplytype'],
 rt:['rate','gstrate','taxrate'],
 txval:['taxablevalue','taxableamount','taxable'],
 iamt:['igst','igstamount','integratedtax','integratedtaxamount'],camt:['cgst','cgstamount','centraltax','centraltaxamount'],samt:['sgst','sgstamount','stateuttax','stateuttaxamount'],csamt:['cess','cessamount'],
 sply:['supplytype'],hsn:['hsnsac','hsn','hsncode','saccode','sac','hsnsaccode'],desc:['description','itemdescription'],uqc:['uqc','unit'],qty:['quantity','qty','totalquantity'],
 nature:['natureofdocument','nature','documenttype'],from:['from','serialfrom','srnofrom'],to:['to','serialto','srnoto'],total:['totalnumber','totalno','total'],cancel:['cancelled','canceled','cancel']
};
const norm=s=>String(s??'').toLowerCase().replace(/[^a-z0-9]/g,'');
const sheetKind=n=>{n=norm(n);
  if(/^(b2ba|b2cl|b2cla|b2csa|cdnra|cdnur|cdnura|exp|expa|at|ata|atadj|atadja|exemp|eco.*|master|help.*|parties|lists)$/.test(n))return null;
  return n.includes('hsn')?'HSN':n.includes('cdn')||n.includes('note')?'CDNR':n.includes('b2b')?'B2B':n.includes('b2c')?'B2CS':n.includes('doc')?'DOCS':null};
const EXTRA=/^(master|help.*|parties|lists)$/;

const now=new Date(),cur=now.getMonth()>=3?now.getFullYear():now.getFullYear()-1;
for(let y=cur;y>=2024;y--)$('fy').add(new Option(y+'-'+String(y+1).slice(2),y));
MN.forEach((m,i)=>$('month').add(new Option(m,i)));
{const p=new Date(now.getFullYear(),now.getMonth()-1,1);$('fy').value=p.getMonth()>=3?p.getFullYear():p.getFullYear()-1;$('month').value=(p.getMonth()+9)%12;}
const period=()=>{const i=+$('month').value,y=+$('fy').value+(i<9?0:1),m=(i+3)%12+1;return {m,y,fp:String(m).padStart(2,'0')+y,label:MN[i]+' '+y}};

function gstinOk(g){
  if(!/^\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z][Z][0-9A-Z]$/.test(g))return false;
  const C='0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';let sum=0;
  for(let i=0;i<14;i++){const p=C.indexOf(g[i])*(i%2?2:1);sum+=Math.floor(p/36)+p%36}
  return C[(36-sum%36)%36]===g[14];
}
function cell(v){
  if(v&&typeof v==='object'&&!(v instanceof Date)){
    if(v.richText)return v.richText.map(t=>t.text).join('').trim();
    if('result' in v)return cell(v.result);
    if('text' in v)return cell(v.text);
    if(v.error||v.formula)return '';
  }
  return typeof v==='string'?v.trim():v??'';
}
function parseDate(v){
  let d,m,y;
  if(v instanceof Date){d=v.getUTCDate();m=v.getUTCMonth()+1;y=v.getUTCFullYear()}
  else if(typeof v==='number'){return parseDate(new Date(Date.UTC(1899,11,30)+v*864e5))}
  else{
    const x=/^(\d{1,2})[-\/. ]([A-Za-z]{3,}|\d{1,2})[-\/. ](\d{2}|\d{4})$/.exec(String(v));if(!x)return null;
    d=+x[1];y=+x[3]<100?2000+ +x[3]:+x[3];
    m=isNaN(x[2])?['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'].indexOf(x[2].slice(0,3).toLowerCase())+1:+x[2];
  }
  const t=new Date(Date.UTC(y,m-1,d));
  if(t.getUTCDate()!==d||t.getUTCMonth()!==m-1)return null;
  return {d,m,y,s:`${String(d).padStart(2,'0')}-${String(m).padStart(2,'0')}-${y}`};
}
function posCode(v){
  const s=String(v).trim();if(!s)return '';
  const n=/^(\d{1,2})(?!\d)/.exec(s);
  if(n){const c=n[1].padStart(2,'0');return STATES[c]?c:null}
  const key=v=>norm(v.replace(/&/g,'and'));
  return Object.keys(STATES).find(c=>key(STATES[c])===key(s))||null;
}
const posLabel=c=>c+'-'+STATES[c];
const plainRate=v=>{const n=Number(String(v).replace(/[%\s]/g,''));if(String(v).trim()===''||!isFinite(n))return v;return String(n>0&&n<1&&!RATES.includes(n)?Math.round(n*10000)/100:n)};
const autoPos=new WeakMap();
const uqcLabel=v=>{const c=String(v).toUpperCase().split('-')[0].trim();return UQC.find(u=>u.split('-')[0]===c)||v};
const invType=v=>{const n=norm(v);return INVTYPES[n.includes('without')||n==='sewop'?2:n.includes('withpayment')||n==='sewp'?1:n.includes('deemed')||n==='de'?3:0]};
const INVCODE=['R','SEWP','SEWOP','DE'];
function tidy(row){
  if(row.uqc)row.uqc=uqcLabel(row.uqc);
  if(row.ityp)row.ityp=invType(row.ityp);
  if(row.ntty)row.ntty=/^c/i.test(row.ntty)?'Credit':/^d/i.test(row.ntty)?'Debit':row.ntty;
  if(row.sply)row.sply=String(row.sply).toUpperCase();
  if(row.rt!==undefined)row.rt=plainRate(row.rt);
  if(row.rchrg)row.rchrg=/^y/i.test(row.rchrg)?'Y':'N';
  if(row.pos){const c=posCode(row.pos);if(c)row.pos=posLabel(c)}
  fillPos(row);
}
function fillPos(row){
  if(!('gstin' in row)||!('pos' in row))return;
  if(row.pos&&row.pos!==autoPos.get(row))return;
  const c=String(row.gstin).replace(/\s/g,'').slice(0,2),v=STATES[c]?posLabel(c):'';
  row.pos=v;autoPos.set(row,v);
}
const paise=n=>Math.round(n*100),rs=p=>p/100;

let result=null;
// HSN number -> description, like Tally (official list in assets/js/hsn-master.js)
const hsnDesc=code=>{const d=(window.GST_HSN_MASTER||{})[String(code??'').replace(/[\s,.]/g,'')]||'';return d.length>160?d.slice(0,157).replace(/\s+\S*$/,'')+'...':d};
const autoDesc=new WeakMap(); // what was filled for a row, so typed text is never overwritten
function fillDesc(row){
  if(row.desc&&row.desc!==autoDesc.get(row))return;
  row.desc=hsnDesc(row.hsn);autoDesc.set(row,row.desc);
}
const TABS={B2B:'B2B',B2CS:'B2C Small',CDNR:'Credit / Debit Notes',HSN:'HSN Summary',DOCS:'Documents'};
const FIELDS={
 B2B:['gstin','cname','inum','idt','rt','txval','pos','rchrg','ityp','val','iamt','camt','samt','csamt'],
 B2CS:['pos','rt','txval','iamt','camt','samt','csamt'],
 CDNR:['gstin','cname','inum','idt','ntty','rt','txval','pos','rchrg','ityp','val','iamt','camt','samt','csamt'],
 HSN:['hsn','sply','desc','uqc','qty','rt','txval','iamt','camt','samt','csamt'],
 DOCS:['nature','from','to','total','cancel']
};
// only these are shown unless "Show all columns" is ticked or a column has data
const MAIN={B2B:['gstin','cname','inum','idt','rt','txval','pos','rchrg','ityp'],B2CS:['pos','rt','txval'],CDNR:['gstin','cname','inum','idt','ntty','rt','txval','pos','rchrg','ityp'],HSN:['hsn','sply','desc','uqc','qty','rt','txval','iamt','camt','samt'],DOCS:['nature','from','to','total','cancel']};
const LABEL=(kind,k)=>COLS[kind][FIELDS[kind].indexOf(k)];
const blank=r=>Object.entries(r).every(([k,v])=>v===''||(k==='rchrg'&&v==='N')||(k==='ityp'&&v==='Regular B2B'));
const newRow=kind=>Object.fromEntries(FIELDS[kind].map(k=>[k,'']));
const pad=kind=>{while(grid[kind].length<10||!blank(grid[kind].at(-1)))grid[kind].push(newRow(kind))};
const grid={};for(const k in TABS){grid[k]=[];pad(k)}
let tab='B2B';
const auto={DOCS:true},autoMade={DOCS:false};
const SELECT={sply:['','B2B','B2C'],uqc:['',...UQC],rchrg:['N','Y'],ityp:INVTYPES,ntty:['','Credit','Debit'],rt:['',...RATES.map(String)],nature:['',...DOCS],pos:['',...Object.keys(STATES).map(c=>c+'-'+STATES[c])]};
// value a drop-down cell shows for what is stored in the row
const shown=(k,v)=>k==='rchrg'?(/^y/i.test(v)?'Y':'N'):k==='ityp'?invType(v):v;
const SHOW={N:'No',Y:'Yes'};

let names={};try{names=JSON.parse(localStorage.getItem('e2j_names'))||{}}catch{}
// heading text -> column key, so a selection copied with headings can be in any order
function headerMap(kind,cells){
  const m={};
  cells.forEach((h,i)=>{const n=norm(h);if(!n)return;const k=FIELDS[kind].find(key=>!(key in m)&&(norm(LABEL(kind,key))===n||(key==='cname'?['customername','partyname','name','customer','receivername'].includes(n):(ALIAS[key]||[]).includes(n))));if(k)m[k]=i});
  return Object.keys(m).length>=2?m:null;
}
const isTotal=cells=>cells.some(v=>/^(grand )?total:?$/i.test(String(v??'').trim()));
function convert(){
  const issues=[],gstin=$('gstin').value.trim().toUpperCase(),P=period(),my=gstin.slice(0,2);
  const data={};
  for(const kind in TABS)data[kind]=grid[kind].map((r,i)=>({r,n:i+1,sheet:TABS[kind]})).filter(x=>!blank(x.r));
  const found=Object.values(data).some(a=>a.length);
  const add=(x,m,t='err')=>issues.push({sheet:x.sheet,n:x.n,m,t});
  const number=(x,k,label)=>{const v=x.r[k];if(v===undefined||v===''||v==='-')return null;const n=Number(String(v).replace(/[,₹%\s]/g,''));if(!isFinite(n)){add(x,label+' is not a number: '+v);return null}if(n<0&&!x.auto)add(x,label+' cannot be negative.');return n};
  // rate, tax split: blank tax columns are calculated, entered ones are checked
  function taxes(x,inter,mixed){
    const txval=number(x,'txval','Taxable Value');if(txval===null){add(x,'Taxable Value is missing.');return null}
    let i=number(x,'iamt','IGST'),c=number(x,'camt','CGST'),s=number(x,'samt','SGST');const cs=number(x,'csamt','Cess')||0;
    const given=i!==null||c!==null||s!==null;
    let rt=number(x,'rt','Rate %');
    if(rt!==null&&rt>0&&rt<0.5&&!RATES.includes(rt))rt=Math.round(rt*10000)/100; // cell formatted as %
    if(rt===null){
      if(!given||!txval){add(x,'Rate % is missing.');return null}
      const calc=((i||0)+(c||0)+(s||0))/txval*100;
      rt=RATES.find(v=>Math.abs(v-calc)<0.05);
      if(rt===undefined){add(x,'Cannot work out the rate from the tax amounts.');return null}
    }
    if(!RATES.includes(rt)){add(x,'Invalid GST rate: '+rt);return null}
    const full=paise(txval*rt/100);
    if(!given){if(inter){i=rs(full);c=s=0}else{i=0;c=s=rs(Math.round(paise(txval)*rt/200))}}
    else{
      i=i||0;c=c||0;s=s||0;
      if(!mixed&&inter&&(c||s))add(x,'Inter-state supply must have IGST only.');
      if(!mixed&&!inter&&i)add(x,'Intra-state supply must have CGST and SGST, not IGST.');
      if(mixed&&Math.abs(paise(c-s))>1)add(x,'CGST and SGST must be equal.');
      if(Math.abs(paise(i+c+s)-full)>100)add(x,`Tax ${rs(paise(i+c+s))} does not match ${rt}% of ${txval}.`,'warn');
    }
    return {rt,txval:paise(txval),iamt:paise(i),camt:paise(c),samt:paise(s),csamt:paise(cs)};
  }
  const mergeItem=(map,t)=>{const o=map.get(t.rt);if(!o)map.set(t.rt,{...t});else for(const k of ['txval','iamt','camt','samt','csamt'])o[k]+=t[k]};
  const itms=map=>[...map.values()].map((t,i)=>({num:i+1,itm_det:{txval:rs(t.txval),rt:t.rt,iamt:rs(t.iamt),camt:rs(t.camt),samt:rs(t.samt),csamt:rs(t.csamt)}}));

  // B2B invoices and credit / debit notes
  function documents(rows,isNote){
    const nameOf=new Map();
    const docs=new Map(),label=isNote?'Note':'Invoice';
    for(const x of rows){
      const g=String(x.r.gstin).toUpperCase().replace(/\s/g,''),no=String(x.r.inum).trim();
      if(!gstinOk(g))add(x,'Invalid Customer GSTIN: '+(g||'(blank)'));
      if(g===gstin)add(x,'Customer GSTIN is the same as the supplier GSTIN.');
      if(!/^[A-Za-z0-9\/-]{1,16}$/.test(no))add(x,`${label} No must be 1-16 characters (letters, numbers, / or -): ${no||'(blank)'}`);
      const d=parseDate(x.r.idt);
      if(!d)add(x,label+' Date is missing or invalid. Use dd-mm-yyyy.');
      else if(d.y*12+d.m>P.y*12+P.m)add(x,`${label} Date ${d.s} is after the return month.`);
      else if(d.y*12+d.m<P.y*12+P.m)add(x,`${label} Date ${d.s} is before the return month. Please confirm.`,'warn');
      let pos=posCode(x.r.pos??'');if(pos===null){add(x,'Unknown Place of Supply: '+x.r.pos);pos=''}pos=pos||g.slice(0,2);
      let ntty='';
      if(isNote){ntty=/^c/i.test(x.r.ntty)?'C':/^d/i.test(x.r.ntty)?'D':'';if(!ntty)add(x,'Note Type must be Credit or Debit.')}
      const type=INVTYPES.indexOf(invType(x.r.ityp??'')),sez=type===1||type===2;
      const t=taxes(x,sez||pos!==my);if(!t)continue;
      if(type===2)t.iamt=t.camt=t.samt=0;
      const key=no.toUpperCase()+'|'+ntty,val=number(x,'val',label+' Value');
      const nm=String(x.r.cname??'').trim();if(nm&&gstinOk(g))names[g]=nm;
      const head={g,no,dt:d?.s||'',pos,rchrg:/^y/i.test(x.r.rchrg??'')?'Y':'N',ntty,inv:INVCODE[type]};
      let doc=docs.get(key);
      if(!doc){doc={...head,vals:[],items:new Map(),x};docs.set(key,doc)}
      else if(['g','dt','pos','rchrg','inv'].some(k=>doc[k]!==head[k]))add(x,`${label} No ${no} is repeated with a different GSTIN, date, place of supply or reverse charge.`);
      if(val!==null)doc.vals.push(paise(val));
      mergeItem(doc.items,t);
    }
    for(const d of docs.values()){
      const sum=[...d.items.values()].reduce((a,t)=>a+t.txval+(d.rchrg==='Y'?0:t.iamt+t.camt+t.samt+t.csamt),0);
      // same total repeated on every rate row = invoice total; different values = row totals
      const added=d.vals.reduce((a,v)=>a+v,0);
      d.val=!d.vals.length?sum:new Set(d.vals).size===1&&Math.abs(d.vals[0]-sum)<=Math.abs(added-sum)?d.vals[0]:added;
      if(Math.abs(d.val-sum)>100)add(d.x,`${label} Value ${rs(d.val)} differs from taxable + tax ${rs(sum)}.`,'warn');
    }
    return [...docs.values()];
  }
  const json={gstin,fp:P.fp},summary=[];

  const total=(name,count,items,sign=1)=>{const s={name,count,txval:0,iamt:0,camt:0,samt:0,csamt:0};for(const t of items)for(const k of ['txval','iamt','camt','samt','csamt'])s[k]+=t[k]*(t.sign||sign);summary.push(s)};
  const group=(docs,key,make)=>{const m=new Map();for(const d of docs){if(!m.has(d.g))m.set(d.g,[]);m.get(d.g).push(make(d))}return [...m].map(([ctin,list])=>({ctin,[key]:list}))};

  const inv=documents(data.B2B,false);
  if(inv.length){
    json.b2b=group(inv,'inv',d=>({inum:d.no,idt:d.dt,val:rs(d.val),pos:d.pos,rchrg:d.rchrg,inv_typ:d.inv,itms:itms(d.items)}));
    total('B2B Invoices',inv.length,inv.flatMap(d=>[...d.items.values()]));
  }
  const notes=documents(data.CDNR,true);
  if(notes.length){
    json.cdnr=group(notes,'nt',d=>({ntty:d.ntty,nt_num:d.no,nt_dt:d.dt,val:rs(d.val),pos:d.pos,rchrg:d.rchrg,inv_typ:d.inv,itms:itms(d.items)}));
    total('Credit / Debit Notes (net)',notes.length,notes.flatMap(d=>[...d.items.values()].map(t=>({...t,sign:d.ntty==='C'?-1:1}))));
  }
  const small=new Map();
  for(const x of data.B2CS){
    let pos=posCode(x.r.pos??'');if(pos===null){add(x,'Unknown Place of Supply: '+x.r.pos);continue}pos=pos||my;
    const t=taxes(x,pos!==my);if(!t)continue;
    const key=pos+'|'+t.rt,o=small.get(key);
    if(!o)small.set(key,{...t,pos});else for(const k of ['txval','iamt','camt','samt','csamt'])o[k]+=t[k];
  }
  if(small.size){
    json.b2cs=[...small.values()].map(t=>({sply_ty:t.pos===my?'INTRA':'INTER',pos:t.pos,typ:'OE',rt:t.rt,txval:rs(t.txval),iamt:rs(t.iamt),camt:rs(t.camt),samt:rs(t.samt),csamt:rs(t.csamt)}));
    total('B2C Small',small.size,[...small.values()]);
  }
  if(auto.DOCS){
    const series=new Map();
    for(const [rows,nature] of [[data.B2B,()=>1],[data.CDNR,x=>/^d/i.test(x.r.ntty)?4:5]])
      for(const x of rows){
        const no=String(x.r.inum).trim();if(!no)continue;
        const m=/^(.*?)(\d+)((?:[\/-](?:20)?\d{2}-\d{2,4})|\D*)$/.exec(no),kind=nature(x),key=kind+'|'+(m?m[1]+'|'+m[3]:'\u0000'+no);
        if(!series.has(key))series.set(key,{kind,list:new Map()});
        series.get(key).list.set(no,m?+m[2]:0);
      }
    if(series.size){
      grid.DOCS=[...series.values()].map(({kind,list})=>{
        const a=[...list].sort((p,q)=>p[1]-q[1]),total=Math.max(a.at(-1)[1]-a[0][1]+1,a.length);
        return {...newRow('DOCS'),nature:DOCS[kind-1],from:a[0][0],to:a.at(-1)[0],total:String(total),cancel:String(total-a.length)};
      }).sort((a,b)=>DOCS.indexOf(a.nature)-DOCS.indexOf(b.nature));
      autoMade.DOCS=true;
      data.DOCS=grid.DOCS.map((r,i)=>({r,n:i+1,sheet:TABS.DOCS,auto:true}));
    }
  }
  const hsn={hsn_b2b:[],hsn_b2c:[]};
  for(const x of data.HSN){
    const code=String(x.r.hsn).replace(/[\s,]/g,'');
    if(!/^\d{4,8}$/.test(code))add(x,'HSN/SAC must be 4 to 8 digits: '+(code||'(blank)'));
    const key=/^b2c$/i.test(String(x.r.sply??'').trim())?'hsn_b2c':'hsn_b2b';
    if(!/^b2[bc]$/i.test(String(x.r.sply??'').trim()))add(x,'Supply Type must be B2B or B2C.');
    // HSN rows carry no place of supply: take the split as entered
    const hasTax=['iamt','camt','samt'].some(k=>x.r[k]!==undefined&&x.r[k]!=='');
    if(!hasTax)add(x,'IGST / CGST / SGST are blank, so CGST + SGST is assumed. For inter-state sales enter IGST.','warn');
    const t=taxes(x,false,hasTax);if(!t)continue;
    const service=code.startsWith('99'),uqc=service?'NA':String(x.r.uqc||'NOS').toUpperCase().split('-')[0].trim(),qty=service?0:number(x,'qty','Quantity')||0;
    if(!service&&!uqc)add(x,'UQC is required for goods (for example NOS, KGS, MTR).');
    if(!service&&!qty)add(x,'Quantity is blank for goods. Please confirm.','warn');
    hsn[key].push({num:hsn[key].length+1,hsn_sc:code,txval:rs(t.txval),iamt:rs(t.iamt),camt:rs(t.camt),samt:rs(t.samt),csamt:rs(t.csamt),desc:hsnDesc(code),user_desc:String(x.r.desc||'')||hsnDesc(code),uqc,qty,rt:t.rt});
  }
  if(data.HSN.length){
    json.hsn=Object.fromEntries(Object.entries(hsn).filter(([,v])=>v.length));
    // cross-check HSN taxable value with the invoice sections
    const have=k=>hsn[k].reduce((a,h)=>a+paise(h.txval),0),want=n=>summary.filter(s=>n.includes(s.name)).reduce((a,s)=>a+s.txval,0);
    for(const [k,label,names] of [['hsn_b2b','B2B',['B2B Invoices','Credit / Debit Notes (net)']],['hsn_b2c','B2C',['B2C Small']]])
      if(Math.abs(have(k)-want(names))>100)issues.push({sheet:'HSN',n:'',t:'warn',m:`HSN ${label} taxable ${rs(have(k))} does not match ${label} sales ${rs(want(names))}.`});
  }else if(summary.length)issues.push({sheet:'HSN',n:'',t:'warn',m:'No HSN summary. The GST portal normally requires it.'});
  const det=new Map();
  for(const x of data.DOCS){
    const s=norm(x.r.nature);
    let no=DOCS.findIndex(d=>norm(d)===s)+1;
    if(!no)no=!s||s.includes('outward')||s==='invoice'||s==='taxinvoice'?1:s.includes('credit')?5:s.includes('debit')?4:0;
    if(!no){add(x,'Unknown Nature of Document: '+x.r.nature);continue}
    const from=String(x.r.from),to=String(x.r.to);
    let tot=number(x,'total','Total Number');const can=number(x,'cancel','Cancelled')||0;
    if(tot===null){const a=/(\d+)$/.exec(from),b=/(\d+)$/.exec(to);tot=a&&b?+b[1]-+a[1]+1:0}
    if(!from||!to||tot<1){add(x,'From, To and Total Number are required.');continue}
    if(can>tot)add(x,'Cancelled is more than Total Number.');
    if(!det.has(no))det.set(no,[]);
    det.get(no).push({num:det.get(no).length+1,from,to,totnum:tot,cancel:can,net_issue:tot-can});
  }
  if(det.size)json.doc_issue={doc_det:[...det].map(([doc_num,docs])=>({doc_num,docs}))};
  return {json,issues,summary,fp:P.fp,gstin,found,parties:[...inv.map(d=>({...d,type:'Invoice'})),...notes.map(d=>({...d,type:d.ntty==='C'?'Credit Note':'Debit Note'}))]};
}

function table(el,head,rows,numFrom){
  el.textContent='';
  const tr=(cells,tag)=>{const r=el.insertRow();cells.forEach((c,i)=>{const e=document.createElement(tag);e.textContent=c;if(i>=numFrom)e.className='n';r.append(e)})};
  tr(head,'th');rows.forEach(c=>tr(c,'td'));
}
const say=(t,c)=>{const d=document.createElement('div');d.className='msg '+c;d.textContent=t;$('msg').append(d)};
const money=p=>rs(p).toLocaleString('en-IN',{minimumFractionDigits:2});
function totals(summary){
  const sum=k=>summary.reduce((a,s)=>a+s[k],0);
  const tx=sum('txval'),c=sum('camt'),sg=sum('samt'),i=sum('iamt');
  $('totals').textContent='';
  for(const [label,v] of [['Taxable Value',tx],['CGST',c],['SGST',sg],['IGST',i],['Total',tx+c+sg+i+sum('csamt')]]){
    const d=document.createElement('div'),b=document.createElement('b');d.textContent=label;b.textContent='₹'+money(v);d.append(b);$('totals').append(d);
  }
}
function run(){
  const was=autoMade[tab];compute();
  // redraw only for auto-filled tabs, so typing in a manual tab keeps its cursor
  if(was||autoMade[tab])draw();else tabs();
}
function compute(){
  for(const k in auto)if(auto[k]&&autoMade[k]){grid[k]=[newRow(k)];autoMade[k]=false}
  totals([]);
  $('msg').textContent='';$('go').disabled=true;$('sumbox').hidden=$('issbox').hidden=true;result=null;
  [...$('grid').rows].forEach(r=>r.className='');
  if(!Object.values(grid).some(a=>a.some(r=>!blank(r))))return;
  if(!gstinOk($('gstin').value.trim().toUpperCase())){return say('Enter a valid Supplier GSTIN.','err')}
  result=convert();
  const {summary}=result,issues=result.issues.filter(i=>i.t==='err'),errors=issues.length;
  for(const i of issues)if(i.sheet===TABS[tab]&&i.n){const r=$('grid').rows[i.n];if(r&&r.className!=='bad')r.className='bad'}
  totals(summary);
  try{localStorage.setItem('e2j_names',JSON.stringify(names))}catch{}
  $('names').replaceChildren(...[...new Set(Object.values(names))].map(n=>new Option(n)));
  if(summary.length){$('sumbox').hidden=false;table($('sum'),['Section','Count','Taxable Value','IGST','CGST','SGST','Cess'],summary.map(s=>[s.name,s.count,money(s.txval),money(s.iamt),money(s.camt),money(s.samt),money(s.csamt)]),1)}
  if(issues.length){$('issbox').hidden=false;table($('iss'),['Tab','Row','Error'],issues.map(i=>[i.sheet,i.n,i.m]),9)}
  if(errors)say(`${errors} error(s) found. Correct the highlighted rows.`,'err');
  else $('go').disabled=false;
}
let timer;const later=()=>{clearTimeout(timer);timer=setTimeout(run,400)};
const columns=()=>FIELDS[tab].filter(k=>$('all').checked||MAIN[tab].includes(k)||grid[tab].some(r=>r[k]!==''));
function tabs(){
  $('tabs').textContent='';
  for(const k in TABS){
    const n=grid[k].filter(r=>!blank(r)).length,b=document.createElement('button');
    b.type='button';b.className='x-btn'+(k===tab?'':' alt');b.textContent=TABS[k]+(n?` (${n})`:'');b.onclick=()=>{tab=k;draw();run()};$('tabs').append(b);
  }
}
function draw(){
  grid.HSN.forEach(fillDesc);
  tabs();
  $('autobox').hidden=auto[tab]===undefined;$('auto').checked=!!auto[tab];
  const t=$('grid'),cols=columns();t.textContent='';
  const h=t.insertRow();for(const c of ['#',...cols.map(k=>LABEL(tab,k))]){const e=document.createElement('th');e.textContent=c;h.append(e)}
  grid[tab].forEach((row,i)=>{
    const tr=t.insertRow(),no=tr.insertCell();no.textContent=i+1;no.className='no';
    for(const k of cols){
      let inp;
      if(SELECT[k]){
        inp=document.createElement('select');
        const v=shown(k,row[k]);
        for(const o of SELECT[k].includes(v)?SELECT[k]:[...SELECT[k],v])inp.add(new Option(k==='rchrg'?SHOW[o]:o,o));
        inp.disabled=!!(auto[tab]&&autoMade[tab]);
      }else{inp=document.createElement('input');inp.readOnly=!!(auto[tab]&&autoMade[tab])}
      inp.value=shown(k,row[k]);inp.dataset.k=k;inp.dataset.i=i;inp.setAttribute('aria-label',LABEL(tab,k)+' row '+(i+1));
      if(k==='cname')inp.setAttribute('list','e2j-names');
      if(k==='desc'){inp.title=row[k];inp.style.minWidth='320px'}
      tr.insertCell().append(inp);
    }
  });
}
$('grid').oninput=e=>{
  const {k,i}=e.target.dataset,row=grid[tab][i];row[k]=e.target.value;
  if(auto[tab]){auto[tab]=false;$('auto').checked=false}
  const set=(key,v)=>{row[key]=v;const el=$('grid').querySelector(`input[data-k="${key}"][data-i="${i}"]`);if(el)el.value=v};
  if(k==='gstin'&&!row.cname){const n=names[row.gstin.toUpperCase().trim()];if(n)set('cname',n)}
  if(k==='cname'&&!row.gstin){const g=Object.keys(names).find(x=>names[x]===row.cname);if(g)set('gstin',g)}
  if(k==='gstin'||k==='cname'){fillPos(row);const el=$('grid').querySelector(`select[data-k="pos"][data-i="${i}"]`);if(el)el.value=row.pos}
  if(tab==='HSN'&&k==='hsn'){fillDesc(row);const d=$('grid').querySelector(`input[data-k="desc"][data-i="${i}"]`);if(d){d.value=row.desc;d.title=row.desc}}
  later();
};
$('grid').onpaste=e=>{
  const el=e.target;if(!el.dataset.k)return;
  const text=e.clipboardData.getData('text/plain').replace(/\r/g,'').replace(/\n+$/,'');
  if(!/[\t\n]/.test(text))return; // single value: normal paste
  e.preventDefault();
  if(auto[tab]){auto[tab]=false;autoMade[tab]=false}
  let lines=text.split('\n').map(l=>l.split('\t').map(v=>v.trim()));
  const map=headerMap(tab,lines[0]);if(map)lines=lines.slice(1);
  lines=lines.filter(c=>c.some(v=>v!=='')&&!isTotal(c));
  const cols=columns(),start=cols.indexOf(el.dataset.k);
  lines.forEach((cells,n)=>{
    const i=+el.dataset.i+n;while(grid[tab].length<=i)grid[tab].push(newRow(tab));
    const row=grid[tab][i];
    if(map)for(const k in map)row[k]=cells[map[k]]??'';
    else cells.forEach((v,c)=>{const k=cols[start+c];if(k)row[k]=v});
    if(row.gstin&&!row.cname)row.cname=names[String(row.gstin).toUpperCase()]||'';
    tidy(row);
  });
  pad(tab);draw();run();
};
$('add').onclick=()=>{for(let i=0;i<10;i++)grid[tab].push(newRow(tab));draw();run()};
$('clear').onclick=()=>{if(!confirm('Clear all rows in '+TABS[tab]+'?'))return;grid[tab]=[];if(auto[tab]!==undefined){auto[tab]=true;autoMade[tab]=false}pad(tab);draw();run()};
$('fix').onclick=()=>{
  let removed=0,cleaned=0;
  for(const kind in TABS){
    const kept=grid[kind].filter(r=>!blank(r)&&!isTotal(Object.values(r)));
    if(kind===tab)removed=grid[kind].length-kept.length;
    for(const row of kept)for(const k in row){
      const old=String(row[k]);
      let v=old.replace(/\s+/g,' ').trim();
      if(k==='gstin')v=v.replace(/\s/g,'').toUpperCase();
      if(k==='inum'||k==='from'||k==='to')v=v.replace(/\s/g,'');
      if(k==='idt')v=parseDate(v)?.s??v;
      if(['val','rt','txval','iamt','camt','samt','csamt','qty','total','cancel'].includes(k)){
        const n=v.replace(/[,₹%\s]/g,'').replace(/^(rs\.?|inr)/i,'');
        if(v==='-')v='';else if(n!==''&&isFinite(n))v=String(Math.round(Number(n)*1000)/1000);
      }
      if(k==='hsn')v=v.replace(/[\s,.]/g,'');
      if(k==='pos'){const c=posCode(v);if(c)v=posLabel(c)}
      if(k==='rt')v=plainRate(v);
      if(k==='uqc'&&v)v=uqcLabel(v);
      if(k==='ityp'&&v)v=invType(v);
      if(k==='sply')v=v.toUpperCase();
      if(k==='rchrg'&&v)v=/^y/i.test(v)?'Y':'N';
      if(k==='ntty'&&v)v=/^c/i.test(v)?'Credit':/^d/i.test(v)?'Debit':v;
      if(v!==old){row[k]=v;cleaned++}
    }
    for(const row of kept){if('cname' in row&&!row.cname)row.cname=names[row.gstin]||'';fillPos(row)}
    grid[kind]=kept.length?kept:[newRow(kind)];
  }
  draw();run();
  say(`Fix applied: ${removed} empty row(s) removed in this tab, ${cleaned} cell(s) cleaned in all tabs.`,'good');
};
$('auto').onchange=()=>{auto[tab]=$('auto').checked;draw();run()};
$('all').onchange=()=>{draw();run()};
$('file').onchange=async e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  $('msg').textContent='';say('Reading the Excel file...','good');
  const wb=new ExcelJS.Workbook();
  try{await wb.xlsx.load(await f.arrayBuffer(),{ignoreNodes:['dataValidations','drawing','conditionalFormatting','hyperlinks']})}catch{$('msg').textContent='';return say('Unable to read the file. Upload an .xlsx Excel file.','err')}
  const loaded={},skipped=[],unsupported=[];
  wb.eachSheet(ws=>{
    const kind=sheetKind(ws.name);
    if(!kind){
      // official template: data starts at row 5 in sections this tool does not support
      let has=false;ws.eachRow((row,n)=>{if(n>4)row.eachCell(c=>{if(cell(c.value)!=='')has=true})});
      if(has&&!EXTRA.test(norm(ws.name)))unsupported.push(ws.name);
      return;
    }
    let map=null;
    ws.eachRow(row=>{
      const vals=[];for(let i=1;i<=row.cellCount;i++)vals[i-1]=cell(row.getCell(i).value);
      if(!map){map=headerMap(kind,vals);return}
      if(isTotal(vals))return;
      const r=newRow(kind);
      for(const k in map){const v=vals[map[k]]??'';r[k]=k==='idt'?(parseDate(v)?.s??String(v)):String(v)}
      if(kind==='HSN'&&!r.sply&&/b2[bc]/i.test(ws.name))r.sply=/b2c/i.test(ws.name)?'B2C':'B2B';
      // drop-down formula rows with nothing typed in them
      if(!blank(r))tidy(r);
      if(!blank(r))(loaded[kind]=loaded[kind]||[]).push(r);
    });
    if(!map&&ws.actualRowCount)skipped.push(ws.name);
  });
  $('msg').textContent='';
  if(!Object.keys(loaded).length){$('msg').textContent='';return say('No data rows found. Use the headings from the template.','err')}
  for(const k in TABS){grid[k]=loaded[k]||[];pad(k)}
  for(const k in auto){auto[k]=!loaded[k];autoMade[k]=false}
  tab=Object.keys(TABS).find(k=>loaded[k]);draw();run();
  if(skipped.length)say('Heading row not recognised in: '+skipped.join(', '),'err');
  if(unsupported.length)say('Not included in the JSON (section not supported): '+unsupported.join(', '),'err');
};
$('gstin').oninput=$('fy').onchange=$('month').onchange=later;
draw();
if(!window.GST_HSN_MASTER){
  const sc=document.createElement('script');sc.src=new URL('../hsn-master.js',import.meta.url);
  sc.onload=()=>{draw();run()};sc.onerror=()=>say('HSN list could not load. Descriptions will not fill.','err');
  document.head.append(sc);
}
$('go').onclick=()=>{
  clearTimeout(timer);run();if(!result||$('go').disabled)return;
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([JSON.stringify(result.json)],{type:'application/json'}));
  a.download=`GSTR1_${result.gstin}_${result.fp}.json`;a.click();
};
$('tpl').onclick=async()=>{
  const wb=new ExcelJS.Workbook(),ROWS=500;
  const head=ws=>ws.getRow(1).eachCell(c=>{c.font={bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF1F3A5F'}}});
  const sheets={};
  for(const [name,cols] of Object.entries(COLS)){
    const ws=sheets[name]=wb.addWorksheet(name,{views:[{state:'frozen',ySplit:1}]});
    ws.columns=cols.map(h=>({header:h,width:h==='Customer Name'||h==='Nature of Document'?36:Math.max(14,h.length+4)}));
    head(ws);
    cols.forEach((h,i)=>{const col=ws.getColumn(i+1);if(/Date/.test(h))col.numFmt='dd-mm-yyyy';if(/No$|HSN|From|^To$/.test(h))col.numFmt='@'});
  }
  const party=wb.addWorksheet('Parties',{views:[{state:'frozen',ySplit:1}]});
  party.columns=[{header:'GSTIN',width:22},{header:'Customer Name',width:45}];head(party);
  const lists=wb.addWorksheet('Lists');
  const source=[Object.entries(STATES).map(([c,n])=>c+'-'+n),RATES,UQC,DOCS];
  source.forEach((list,i)=>list.forEach((v,r)=>lists.getCell(r+1,i+1).value=v));
  lists.getColumn(1).width=45;lists.getColumn(4).width=55;
  const ref=(col,i)=>`Lists!$${col}$1:$${col}$${source[i].length}`;
  const DROP={'Place of Supply':ref('A',0),'Rate %':ref('B',1),'UQC':ref('C',2),'Nature of Document':ref('D',3),
    'Customer Name':`Parties!$B$2:$B$${ROWS+1}`,'Reverse Charge':'"N,Y"','Invoice Type':`"${INVTYPES}"`,'Note Supply Type':`"${INVTYPES}"`,'Note Type':'"Credit,Debit"','Supply Type':'"B2B,B2C"'};
  for(const [name,ws] of Object.entries(sheets)){
    const cols=COLS[name];
    for(let r=2;r<=ROWS+1;r++){
      cols.forEach((h,i)=>{if(DROP[h])ws.getCell(r,i+1).dataValidation={type:'list',allowBlank:true,formulae:[DROP[h]],showErrorMessage:h!=='Customer Name'}});
      // picking a customer name fills the GSTIN from the Parties sheet
      if(cols[0]==='Customer GSTIN')ws.getCell(r,1).value={formula:`IFERROR(INDEX(Parties!$A:$A,MATCH(B${r},Parties!$B:$B,0))&"","")`,result:''};
    }
  }
  const h=wb.addWorksheet('Help');h.getColumn(1).width=110;
  ['Do not change the sheet names or headings. Leave unused sheets empty.',
   'First enter your customers in the Parties sheet. In B2B / CDNR pick the Customer Name and the GSTIN is filled automatically (or type the GSTIN).',
   'Dates: dd-mm-yyyy. Place of Supply: blank = customer state (B2CS: your state).',
   'B2B / CDNR: one row per rate. IGST / CGST / SGST may be left blank; they are calculated from Rate %.',
   'HSN: one row per HSN and rate. A row may have IGST and also CGST + SGST. UQC and Quantity are needed for goods.',
   'DOCS: Nature of Document (blank = Invoices for outward supply), From, To, Total Number, Cancelled.'].forEach(t=>h.addRow([t]));
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([await wb.xlsx.writeBuffer()]));a.download='GSTR1 Excel Template.xlsx';a.click();
};
}
