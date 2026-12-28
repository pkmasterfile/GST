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
<div id="j2x-grid" class="j2x-grid"></div>`;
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
  $('go').textContent=n?`Download Excel (${n} ${n>1?'months':'month'})`:'Download Excel';
}
window.ondragover=window.ondrop=e=>e.preventDefault();
$('bulk').onchange=e=>{add([...e.target.files]);e.target.value=''};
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
