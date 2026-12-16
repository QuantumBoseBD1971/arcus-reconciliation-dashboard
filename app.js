/* Arcus Reconciliation | ITSD-486690. All parsing/calculation/export runs locally in the browser. */
'use strict';
const $ = id => document.getElementById(id);
const gbp = n => n == null ? '—' : new Intl.NumberFormat('en-GB',{style:'currency',currency:'GBP'}).format(n/100);
const moneyText = n => n==null?'':(n/100).toFixed(2);
const esc = s => String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));
const roundHalfAway = n => n >= 0 ? Math.floor(n+0.500000001) : -Math.floor(-n+0.500000001);
const parseNum = v => {const n=Number(String(v??'0').replace(/[,£ ]/g,''));return Number.isFinite(n)?n:0;};
const cents = v => roundHalfAway(parseNum(v)*100);
const normText = v => String(v??'').trim();
const letterIndex = s => [...s].reduce((a,c)=>a*26+c.charCodeAt(0)-64,0)-1;
const colLetters = i => {let s='';for(let n=i+1;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
const fileBuffer = f => f.arrayBuffer();
const innerText = (node,tag) => node?.getElementsByTagNameNS('*',tag)?.[0]?.textContent??'';
const XML = text => {const doc=new DOMParser().parseFromString(text,'application/xml');if(doc.getElementsByTagName('parsererror').length)throw Error('Invalid Excel XML');return doc;};
const localName = node => node.localName||node.nodeName;
const nodeKids = (n,name) => Array.from(n?.children||n?.childNodes||[]).filter(el=>el.nodeType===1&&localName(el)===name);
const findChild = (n,name) => nodeKids(n,name)[0];
function formatDate(v){let num=Number(v);if(v==null||v==='')return '';if(Number.isFinite(num)&&num>1000&&num<150000){let d=new Date(Date.UTC(1899,11,30)+Math.floor(num)*86400000);return d.toISOString().slice(0,10);}return String(v).slice(0,10);}
async function readExcel(file){
 if(!/\.xlsx$/i.test(file.name))throw Error(`${file.name}: only .xlsx is supported`);
 const zip=await JSZip.loadAsync(await fileBuffer(file));const path=p=>zip.file(p);
 const wbFile=path('xl/workbook.xml');if(!wbFile)throw Error(`${file.name}: invalid workbook (workbook.xml missing)`);
 const wb=XML(await wbFile.async('string'));
 const relsFile=path('xl/_rels/workbook.xml.rels');if(!relsFile)throw Error('Missing workbook relationships');
 const rels=XML(await relsFile.async('string'));
 const firstSheet=wb.getElementsByTagNameNS('*','sheet')[0];if(!firstSheet)throw Error(`${file.name}: no worksheets`);
 const id=firstSheet.getAttribute('r:id')||firstSheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');
 const rel=Array.from(rels.getElementsByTagNameNS('*','Relationship')).find(n=>n.getAttribute('Id')===id);
 if(!rel)throw Error(`${file.name}: worksheet relationship not found`);
 let target=rel.getAttribute('Target').replace(/^\//,'');
 if(!target.startsWith('xl/'))target='xl/'+target;
 const parts=[];for(const part of target.split('/')){if(part==='..')parts.pop();else if(part&&part!=='.')parts.push(part);}target=parts.join('/');
 const sheetFile=path(target);if(!sheetFile)throw Error(`${file.name}: cannot open first worksheet`);
 let shared=[];
 if(path('xl/sharedStrings.xml')){
 const sharedXML=XML(await path('xl/sharedStrings.xml').async('string'));
 shared=Array.from(sharedXML.getElementsByTagNameNS('*','si')).map(n=>Array.from(n.getElementsByTagNameNS('*','t')).map(x=>x.textContent||'').join(''));
 }
 const sheet=XML(await sheetFile.async('string'));
 return Array.from(sheet.getElementsByTagNameNS('*','sheetData')[0]?.getElementsByTagNameNS('*','row')||[]).map(row=>{
  const obj={};for(const cell of nodeKids(row,'c')){
   const col=(cell.getAttribute('r')||'').match(/^[A-Z]+/)?.[0];if(!col)continue;
   let value=innerText(cell,'v');const type=cell.getAttribute('t');
   if(type==='s')value=shared[Number(value)]??'';
   if(type==='inlineStr')value=Array.from(cell.getElementsByTagNameNS('*','t')).map(x=>x.textContent||'').join('');
   if(value!=='')obj[col]=value;
  }return obj;
 }).filter(x=>Object.keys(x).length>0);
}
function contactParts(value){
 const raw=normText(value).replace(/\s+/g,' ');
 const match=raw.match(/^(.*?)(?:\s+|^)(\d+)$/);
 return match?{name:match[1].trim(),id:match[2]}:{name:raw,id:''};
}
function distinctValue(rows,key){
 return [...new Set(rows.map(x=>normText(x[key])).filter(Boolean))].join(' | ');
}
function normalId(branch,number){const b=normText(branch).toUpperCase().replaceAll('/','');let n=normText(number).replace(/\.0$/,'');if(/^\d+$/.test(n))n=n.padStart(6,'0');return b+'/'+n;}
function readTier(fileName,rows){
 if(rows[0]?.E?.trim().toUpperCase()!=='ORDER NUMBER'||rows[0]?.R?.trim().toUpperCase()!=='LINE TOTAL')throw Error(`${fileName}: not an original IMS tier report. Expected E1 = ORDER NUMBER and R1 = LINE TOTAL.`);
 const lines=[];for(let i=1;i<rows.length;i++){
  const r=rows[i];if(!r.A||!r.C)continue;
  const qty=parseNum(r.N), net=cents(r.R), price=qty?roundHalfAway(net/qty):0;
  const rounded=qty?roundHalfAway((price/100)*qty*100):net;
  const vat=roundHalfAway(net*0.2);
  lines.push({invoice:normalId(r.B,r.C),date:formatDate(r.A),wo:normText(r.E),branch:normText(r.B),engineer:normText(r.F),contact:contactParts(r.F).name,engineerId:contactParts(r.F).id,product:normText(r.P),description:normText(r.Q),chargeable:normText(r.H),company:normText(r.D),qty,price,net,vat,gross:net+vat,roundedNet:rounded,variance:rounded-net,source:fileName,sourceRow:i+1,account:(fileName.match(/(?:^|\D)(\d{8})(?:\D|$)/)||[])[1]||'Unspecified'});
 }return lines;
}
function readStatement(fileName,rows){
 if(!rows.slice(0,15).some(r=>normText(r.D).toLowerCase()==='transaction'&&normText(r.E).toLowerCase()==='number'))throw Error(`${fileName}: statement headings not found (Transaction D / Number E).`);
 const statement=new Map(),statementDates=new Map(),duplicates=[];
 for(const r of rows){if(normText(r.D).toLowerCase()!=='invoice')continue;const id=normText(r.E).toUpperCase();if(!id)continue;if(statement.has(id))duplicates.push(id);statement.set(id,cents(r.J));statementDates.set(id,formatDate(r.F));}
 if(!statement.size)throw Error(`${fileName}: no invoices found in statement`);
 return {statement,statementDates,duplicates};
}
function reconcile(lines,statement,tolerance,statementDates=new Map()){
 const grouped=new Map();for(const line of lines){if(!grouped.has(line.invoice))grouped.set(line.invoice,[]);grouped.get(line.invoice).push(line);}
 const dates=lines.map(l=>l.date).filter(d=>/^\d{4}-\d{2}-\d{2}$/.test(d)).sort();const coverageStart=dates[0]||null,coverageEnd=dates.at(-1)||null;
 const docs=[];
 for(const [invoice,ls] of [...grouped].sort((a,b)=>a[0].localeCompare(b[0]))){
  const first=ls[0],sum=k=>ls.reduce((a,v)=>a+v[k],0),net=sum('net'),vat=sum('vat'),gross=net+vat,qty=sum('qty'),roundedNet=sum('roundedNet'),variance=roundedNet-net;
  const statementValue=statement.get(invoice),diff=statementValue==null?null:gross-statementValue;
  const status=statementValue==null?'MISSING FROM STATEMENT':diff===0?'MATCH':Math.abs(diff)<=tolerance?'PENNY DIFFERENCE':'MISMATCH';
  const single=key=>{const vals=[...new Set(ls.map(r=>r[key]).filter(Boolean))];return vals.length===1?vals[0]:vals.length?'MULTIPLE '+(key==='wo'?'WO':'ITEMS'):'';};
  docs.push({invoice,date:first.date,wo:single('wo'),account:first.account,branch:first.branch,company:distinctValue(ls,'company'),contact:distinctValue(ls,'contact'),engineerId:distinctValue(ls,'engineerId'),product:distinctValue(ls,'product'),description:distinctValue(ls,'description'),chargeable:distinctValue(ls,'chargeable'),lineCount:ls.length,quantity:qty,unitPrice:qty?roundHalfAway(roundedNet/qty):0,net,vat,gross,statement:statementValue??null,difference:diff,roundedPriceNet:roundedNet,roundingVariance:variance,sourceFiles:[...new Set(ls.map(x=>x.source))].join(', '),status,highlighted:variance!==0||status!=='MATCH'});
 }
 const statementOnly=[...statement].filter(([k])=>!grouped.has(k)).sort((a,b)=>a[0].localeCompare(b[0])).map(([invoice,statement])=>{
  const date=statementDates.get(invoice)||'';
  const valid=/^\d{4}-\d{2}-\d{2}$/.test(date);
  const status=!valid||!coverageStart?'DATE UNAVAILABLE — REVIEW':date<coverageStart?'BEFORE SELECTED COVERAGE — INFO':date>coverageEnd?'AFTER SELECTED COVERAGE — INFO':'WITHIN SELECTED COVERAGE — REVIEW';
  return {invoice,date,statement,status};
 });
 return {docs,statementOnly,coverageStart,coverageEnd};
}
const columns={
 invoices:[['Invoice','invoice'],['Date','date'],['WO','wo'],['Lines','lineCount'],['Qty','quantity'],['Avg K (2dp)','unitPrice'],['Contact (D/F)','contact'],['Item Code (H)','product'],['Item Description (I)','description'],['Engineer ID (Q)','engineerId'],['Net','net'],['VAT','vat'],['Gross','gross'],['Statement','statement'],['Difference','difference'],['Status','status'],['Rounding impact','roundingVariance']],
 exceptions:[['Invoice','invoice'],['Gross','gross'],['Statement','statement'],['Difference','difference'],['Price rounding variance','roundingVariance'],['Status','status'],['Weekly file','sourceFiles']],
 audit:[['Invoice','invoice'],['WO','wo'],['Item Code','product'],['Item Description','description'],['Contact','contact'],['Engineer ID','engineerId'],['Qty','qty'],['Rounded unit price K','price'],['IMS net','net'],['Net from rounded K','roundedNet'],['Difference','variance'],['VAT','vat'],['Gross','gross'],['Weekly file','source'],['Source row','sourceRow']],
 statementOnly:[['Invoice','invoice'],['Statement date','date'],['Statement gross','statement'],['Coverage','status']],
 sources:[['File','name'],['Source lines','lineCount'],['Notes','notes']]
};
const currencyKeys=new Set(['net','vat','gross','statement','difference','roundedNet','variance','roundedPriceNet','roundingVariance','price','unitPrice']);
const numbersKeys=new Set(['quantity','qty','lineCount','sourceRow']);
const formatValue=(v,key)=>v==null?'—':currencyKeys.has(key)?gbp(v):numbersKeys.has(key)?Number(v).toLocaleString('en-GB',{maximumFractionDigits:3}):String(v);
let state=null,activeTab='invoices',page=0;const PAGE_SIZE=25;
function setMsg(msg,kind=''){ $('progress').textContent=msg;$('progress').className='status '+kind;}
function currentRows(){if(!state)return[];const {docs,lines,statementOnly,sources}=state;let arr=activeTab==='invoices'?docs:activeTab==='exceptions'?docs.filter(d=>d.status!=='MATCH'):activeTab==='audit'?lines:activeTab==='statementOnly'?statementOnly:sources;
 const q=$('search').value.trim().toLowerCase(),status=$('statusFilter').value;
 if(status&&(activeTab==='invoices'||activeTab==='exceptions'))arr=arr.filter(x=>x.status===status);
 if(q)arr=arr.filter(x=>Object.values(x).some(v=>String(v??'').toLowerCase().includes(q)));
 return arr;}
function renderTable(){
 const rows=currentRows(),cols=columns[activeTab];$('tablehead').innerHTML='<tr>'+cols.map(([label])=>`<th>${esc(label)}</th>`).join('')+'</tr>';
 const max=Math.max(1,Math.ceil(rows.length/PAGE_SIZE));page=Math.min(page,max-1);const slice=rows.slice(page*PAGE_SIZE,(page+1)*PAGE_SIZE);
 $('tablebody').innerHTML=slice.length?slice.map(row=>{
  const cls=row.status==='MISMATCH'||row.status==='MISSING FROM STATEMENT'?'row-red':row.highlighted||row.variance?'row-yellow':'';
  return `<tr class="${cls}" ${row.invoice&&activeTab!=='statementOnly'?`data-invoice="${esc(row.invoice)}"`:''}>${cols.map(([,key])=>`<td>${key==='status'?`<span class="status-tag ${row.status==='MATCH'?'match':row.status==='PENNY DIFFERENCE'?'penny':'bad'}">${esc(row.status)}</span>`:esc(formatValue(row[key],key))}</td>`).join('')}</tr>`;
 }).join(''):`<tr><td colspan="${cols.length}" class="empty">No results for this view.</td></tr>`;
 $('shown').textContent=`${rows.length.toLocaleString()} record(s)`;$('pageIndicator').textContent=`${page+1} / ${max}`;$('prev').disabled=page<=0;$('next').disabled=page>=max-1;
 document.querySelectorAll('tr[data-invoice]').forEach(tr=>tr.addEventListener('click',()=>showDetail(tr.dataset.invoice)));
}
function showDetail(id){const doc=state.docs.find(x=>x.invoice===id);if(!doc)return;
 const source=state.lines.filter(x=>x.invoice===id);$('detail').hidden=false;$('detailTitle').textContent=`Invoice ${id} · ${doc.status}`;
 const meta=[['Contact (D and F)',doc.contact],['Item code (H)',doc.product],['Item description (I)',doc.description],['Engineer ID (Q)',doc.engineerId]];
 const metaHtml=meta.map(([label,value])=>`<div><small>${esc(label)}</small><strong>${esc(value||'—')}</strong></div>`).join('');
 $('detailData').innerHTML=`<div class="detail-grid">${metaHtml}<div><small>Original IMS gross</small><strong>${gbp(doc.gross)}</strong></div><div><small>Statement gross</small><strong>${gbp(doc.statement)}</strong></div><div><small>Reconciliation difference</small><strong>${gbp(doc.difference)}</strong></div><div><small>Rounded-price net impact</small><strong>${gbp(doc.roundingVariance)}</strong></div></div><p class="detail-note">Multiple distinct source values are separated by |. The table below retains each item, contact and engineer relationship.</p><div class="tablewrap"><table><thead><tr><th>Source file / row</th><th>WO</th><th>Contact</th><th>Item code</th><th>Item description</th><th>Engineer ID</th><th>Quantity</th><th>Unit K</th><th>IMS net</th><th>Rounded net</th><th>VAT</th><th>Gross</th></tr></thead><tbody>${source.map(l=>`<tr class="${l.variance?'row-yellow':''}"><td>${esc(l.source)} #${l.sourceRow}</td><td>${esc(l.wo)}</td><td>${esc(l.contact)}</td><td>${esc(l.product)}</td><td>${esc(l.description)}</td><td>${esc(l.engineerId)}</td><td>${l.qty}</td><td>${gbp(l.price)}</td><td>${gbp(l.net)}</td><td>${gbp(l.roundedNet)}</td><td>${gbp(l.vat)}</td><td>${gbp(l.gross)}</td></tr>`).join('')}</tbody></table></div>`;
 $('detail').scrollIntoView({behavior:'smooth',block:'nearest'});
}
function render(){if(!state)return;
 const {docs,lines,statementOnly,sources,duplicates,statementName}=state;
 const counts={MATCH:0,'PENNY DIFFERENCE':0,MISMATCH:0,'MISSING FROM STATEMENT':0};docs.forEach(d=>counts[d.status]++);
 const matches=counts.MATCH,pennies=counts['PENNY DIFFERENCE'],errors=counts.MISMATCH+counts['MISSING FROM STATEMENT'];
 $('kLines').textContent=lines.length.toLocaleString();$('kDocs').textContent=docs.length.toLocaleString();$('kMatch').textContent=matches.toLocaleString();$('kExcept').textContent=(docs.length-matches).toLocaleString();$('kRate').textContent=(docs.length?100*matches/docs.length:0).toFixed(1)+'%';
 $('legMatch').textContent=matches;$('legPenny').textContent=pennies;$('legError').textContent=errors;
 $('matchBar').style.width=(docs.length?matches/docs.length*100:0)+'%';$('pennyBar').style.width=(docs.length?pennies/docs.length*100:0)+'%';$('errorBar').style.width=(docs.length?errors/docs.length*100:0)+'%';
 $('coverageLabel').textContent=`${sources.length} report(s) + 1 statement`;
 $('gross').textContent=gbp(docs.reduce((a,d)=>a+d.gross,0));$('stmtGross').textContent=gbp(docs.reduce((a,d)=>a+(d.statement??0),0));$('roundedDiff').textContent=gbp(docs.reduce((a,d)=>a+d.roundingVariance,0));
 $('invoiceCount').textContent=docs.length;$('exceptionCount').textContent=docs.length-matches;$('auditCount').textContent=lines.length;$('stmtCount').textContent=statementOnly.length;
 $('notice').className='notice'+(errors||pennies||duplicates.length?' alert':'');
 const actionable=statementOnly.filter(x=>x.status.includes('REVIEW')).length;
 $('notice').innerHTML=`<strong>${matches} of ${docs.length} invoice documents matched exactly.</strong> ${errors?'Review '+errors+' missing/mismatched invoice(s). ':''}${pennies?'There are '+pennies+' penny difference(s). ':''}${duplicates.length?'Warning: '+duplicates.length+' duplicate statement ID(s). ':''}${actionable} statement-only invoice(s) need date-coverage review; ${statementOnly.length-actionable} outside selected coverage (informational). Source coverage ${esc(state.coverageStart||'unknown')} to ${esc(state.coverageEnd||'unknown')}.`;
 $('export').disabled=false;$('statusFilter').style.display=['invoices','exceptions'].includes(activeTab)?'':'none';renderTable();
}
const tierFiles=()=>Array.from($('tiers').files||[]);
function showSelected(){const tiers=tierFiles();$('tierFiles').innerHTML=tiers.length?tiers.map(x=>`<div class="fileentry">${esc(x.name)}</div>`).join(''):'No weekly reports selected';const f=$('statement').files?.[0];$('stmtFile').innerHTML=f?`<div class="fileentry">${esc(f.name)}</div>`:'No statement selected';}
$('tiers').addEventListener('change',showSelected);$('statement').addEventListener('change',showSelected);
$('run').addEventListener('click',async()=>{
 const files=tierFiles(),stmt=$('statement').files?.[0];if(!files.length||!stmt){setMsg('Select one or more weekly reports and a statement first.','error');return;}
 $('run').disabled=true;$('export').disabled=true;setMsg('Reading Excel files locally…');
 try{
  const lines=[],sources=[];const signatures=new Set();
  for(const f of files){const bytes=await fileBuffer(f);const signature=f.name+':'+bytes.byteLength;if(signatures.has(signature))throw Error(`Duplicate uploaded file: ${f.name}`);signatures.add(signature);
   const rows=await readExcel(new File([bytes],f.name));const data=readTier(f.name,rows);lines.push(...data);sources.push({name:f.name,lineCount:data.length,notes:'Original weekly IMS file · read-only'});
  }
  if(!lines.length)throw Error('Selected tier reports contain no invoice lines');
  const {statement,statementDates,duplicates}=readStatement(stmt.name,await readExcel(stmt));
  const result=reconcile(lines,statement,Number($('tolerance').value),statementDates);
  state={...result,lines,sources,statementName:stmt.name,duplicates};page=0;activeTab='invoices';$('search').value='';$('statusFilter').value='';document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('active',t.dataset.tab==='invoices'));
  render();setMsg(`${lines.length} lines across ${files.length} file(s) processed successfully.`, 'ok');
 }catch(e){state=null;$('export').disabled=true;setMsg('Processing failed: '+e.message,'error');$('notice').innerHTML='<strong>Input error.</strong> '+esc(e.message);$('notice').className='notice alert';}
 finally{$('run').disabled=false;}
});
$('demo').addEventListener('click',()=>{
 const lines=[{invoice:'ABC/000101',date:'2026-11-02',wo:'WO-123',branch:'ABC',engineer:'Engineer 1',product:'ITEM-1',description:'Test product',qty:2,price:1012,net:2025,vat:405,gross:2430,roundedNet:2024,variance:-1,source:'SYNTHETIC_WEEK1.xlsx',sourceRow:2,account:'TEST-ACCT'}, {invoice:'ABC/000101',date:'2026-11-02',wo:'WO-123',branch:'ABC',engineer:'Engineer 1',product:'ITEM-2',description:'Test product 2',qty:1,price:500,net:500,vat:100,gross:600,roundedNet:500,variance:0,source:'SYNTHETIC_WEEK1.xlsx',sourceRow:3,account:'TEST-ACCT'}, {invoice:'ABC/000102',date:'2026-11-03',wo:'WO-456',branch:'ABC',engineer:'Engineer 2',product:'ITEM-3',description:'Test',qty:1,price:1000,net:1000,vat:200,gross:1200,roundedNet:1000,variance:0,source:'SYNTHETIC_WEEK1.xlsx',sourceRow:4,account:'TEST-ACCT'}];
 state={...reconcile(lines,new Map([['ABC/000101',3030],['XYZ/123456',2500]]),2),lines,sources:[{name:'SYNTHETIC_WEEK1.xlsx',lineCount:3,notes:'Synthetic demo · no customer records'}],statementName:'SYNTHETIC_STATEMENT.xlsx',duplicates:[]};activeTab='invoices';page=0;document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('active',t.dataset.tab==='invoices'));render();setMsg('Loaded synthetic demonstration data. No customer records used.','ok');
});
document.querySelectorAll('.tab').forEach(btn=>btn.addEventListener('click',()=>{activeTab=btn.dataset.tab;page=0;document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('active',t===btn));$('statusFilter').value='';if(state)render();}));
$('search').addEventListener('input',()=>{page=0;renderTable();});$('statusFilter').addEventListener('change',()=>{page=0;renderTable();});
$('prev').addEventListener('click',()=>{page=Math.max(0,page-1);renderTable();});$('next').addEventListener('click',()=>{page++;renderTable();});
$('detailClose').addEventListener('click',()=>{$('detail').hidden=true;});
$('help').addEventListener('click',()=>$('helpDialog').showModal());$('helpClose').addEventListener('click',()=>$('helpDialog').close());
// Write a standards-compliant, self-contained .xlsx (no server or external libraries at runtime).
const exportColumns=[
 ['Summary',[['Metric','metric'],['Result','value'],['Explanation / action','notes']]],
 ['Consolidated',[['Invoice Number','invoice'],['Invoice Date','date'],['WO No','wo'],['Contact who placed order','contact'],['Card Number','cardNumber'],['Contact who authorised order','contact'],['Company','company'],['Item Code','product'],['Item Description','description'],['Unit Quantity','quantity'],['Unit Price (weighted 2dp)','unitPrice'],['Line Total','net'],['Tax Amount','vat'],['Gross','gross'],['Original Invoice if credit','creditOriginal'],['Chargeable?','chargeable'],['Engineer ID No','engineerId'],['CEF Store Name','branch'],['Original Lines','lineCount'],['Statement Gross','statement'],['Difference','difference'],['Status','status'],['Net from Rounded K','roundedPriceNet'],['Price Rounding Variance','roundingVariance'],['Source Files','sourceFiles'],['IMS Account','account']]],
 ['Reconciliation',[['Invoice','invoice'],['IMS Net','net'],['IMS VAT','vat'],['IMS Gross','gross'],['Statement Gross','statement'],['Difference','difference'],['Status','status'],['Price Rounding Variance','roundingVariance'],['Source Files','sourceFiles']]],
 ['Line Audit',[['Invoice','invoice'],['Date','date'],['WO','wo'],['Contact (Tier F)','contact'],['Engineer ID (Tier F)','engineerId'],['Item Code (Tier P)','product'],['Item Description (Tier Q)','description'],['Quantity','qty'],['Rounded Unit Price K','price'],['Original IMS Net','net'],['Net from Rounded K','roundedNet'],['Price Rounding Variance','variance'],['VAT','vat'],['Gross','gross'],['Weekly File','source'],['Original Row','sourceRow']]],
 ['Statement Only',[['Invoice','invoice'],['Statement Date','date'],['Statement Gross','statement'],['Coverage Status','status']]],
 ['Source Files',[['File','name'],['Lines','lineCount'],['Notes','notes']]]
];
function excelCell(v,ref,key,style){if(v==null)return'';if(currencyKeys.has(key)){const currencyStyle=style===2?5:style===3?6:4;return `<c r="${ref}" s="${currencyStyle}"><v>${(Number(v)/100).toFixed(2)}</v></c>`;}if(numbersKeys.has(key)||key==='unitPrice'){return `<c r="${ref}" s="${style||0}"><v>${Number(v)}</v></c>`;}const s=String(v);return `<c r="${ref}" s="${style||0}" t="inlineStr"><is><t xml:space="preserve">${esc(s)}</t></is></c>`;}
function sheetXML(cols,data,kind){const rows=[];
 rows.push(`<row r="1" ht="27" customHeight="1">${cols.map(([label],i)=>excelCell(label,colLetters(i)+'1','',1)).join('')}</row>`);
 data.forEach((rec,j)=>{const row=j+2;let fill=0;if(kind==='Consolidated'||kind==='Reconciliation'){fill=rec.status==='MISMATCH'||rec.status==='MISSING FROM STATEMENT'?3:rec.highlighted?2:0;}else if(kind==='Line Audit'&&rec.variance!==0)fill=2;
  rows.push(`<row r="${row}">${cols.map(([,key],i)=>excelCell(rec[key],colLetters(i)+row,key,fill)).join('')}</row>`);
 });
 const colWidths=cols.map(([label,key],i)=>`<col min="${i+1}" max="${i+1}" width="${key==='sourceFiles'||key==='source'||key==='name'?46:key==='status'?36:key==='notes'?88:key==='metric'?36:key==='value'?42:key==='contact'||key==='product'||key==='description'?48:Math.min(30,Math.max(15,label.length+4))}" customWidth="1"/>`).join('');
 const span=colLetters(cols.length-1);return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${span}${data.length+1}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${colWidths}</cols><sheetData>${rows.join('')}</sheetData><autoFilter ref="A1:${span}${data.length+1}"/></worksheet>`;}
async function buildExcel(){const zip=new JSZip();const set=(p,v)=>zip.file(p,v);
 const docs=state.docs,statementOnly=state.statementOnly;
 const matches=docs.filter(d=>d.status==='MATCH'),exceptions=docs.filter(d=>d.status!=='MATCH');
 const sum=(xs,key)=>xs.reduce((v,x)=>v+(x[key]??0),0);
 const actionableStatementOnly=statementOnly.filter(s=>s.status.includes('REVIEW'));
 const summary=[
  {metric:'Arcus — Monthly Reconciliation',value:$('month').value,notes:'Generated from selected weekly IMS files and monthly statement'},
  {metric:'Weekly coverage start',value:state.coverageStart||'Unknown',notes:'Earliest transaction date in selected weekly files'},
  {metric:'Weekly coverage end',value:state.coverageEnd||'Unknown',notes:'Latest transaction date in selected weekly files'},
  {metric:'Weekly files',value:String(state.sources.length),notes:'See Source Files for original names'},
  {metric:'Source invoice lines',value:String(state.lines.length),notes:'Line-level calculations retained in Line Audit'},
  {metric:'Consolidated invoices',value:String(docs.length),notes:'Exactly one row per invoice document'},
  {metric:'Exact statement matches',value:String(matches.length),notes:'Gross matches statement to the penny'},
  {metric:'Invoice exceptions',value:String(exceptions.length),notes:'Includes missing, mismatched or penny-difference invoices'},
  {metric:'IMS gross',value:gbp(sum(docs,'gross')),notes:'Original invoiced line net + rounded line VAT'},
  {metric:'Exact-matched statement gross',value:gbp(sum(matches,'statement')),notes:'Statement totals for exact-matched invoice documents'},
  {metric:'Outstanding exception gross',value:gbp(sum(exceptions,'gross')),notes:'Invoice gross requiring review; not an accounting adjustment'},
  {metric:'Rounded K impact invoices',value:String(docs.filter(d=>d.roundingVariance!==0).length),notes:'Difference between rounded unit-price extension and original IMS net'},
  {metric:'Rounded K net variance',value:gbp(sum(docs,'roundingVariance')),notes:'Audit only: original IMS net preserved for reconciliation'},
  {metric:'Statement-only invoices',value:String(statementOnly.length),notes:'Statement documents not in uploaded weekly reports'},
  {metric:'Statement-only requiring review',value:String(actionableStatementOnly.length),notes:'Within selected date coverage, or missing a reliable date'},
  {metric:'Statement-only outside coverage',value:String(statementOnly.length-actionableStatementOnly.length),notes:'Historical/later dates — informational, not automatically missing'},
  {metric:'Legend — YELLOW',value:'Unit-price rounding impact',notes:'Entire invoice row highlighted; see Line Audit for source-line values'},
  {metric:'Legend — RED',value:'Reconciliation exception',notes:'Missing invoice or mismatch; review before sending to customer'},
  {metric:'Weighted average unit K',value:'Display only',notes:'One invoice row may contain multiple products. K is a rounded weighted-average and must not be multiplied to recalculate invoice net.'},
  {metric:'Reconciliation basis',value:'Original IMS net',notes:'VAT rounded per original IMS source line; no silent adjustment to force a statement match'},
  {metric:'Statement file',value:state.statementName,notes:'Read-only monthly customer statement'}
 ];
 summary.push({metric:'Additional Arcus template fields',value:'D, F, H, I, Q',notes:'D/F contact and Q engineer ID split from Tier F. H item code comes from Tier P; I description from Tier Q. Distinct values joined by | and detailed in Line Audit.'});
 const sources=[...state.sources,{name:state.statementName,lineCount:state.statementOnly.length,notes:'Customer statement; statement-only items require period review'},{name:'Reporting month',lineCount:0,notes:$('month').value+' (user-selected reporting label; no implicit date filtering)'}];
 const datasets=[summary,state.docs,state.docs,state.lines,state.statementOnly,sources];
 const ct=['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'];
 exportColumns.forEach(([name,cols],i)=>{ct.push(`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);set(`xl/worksheets/sheet${i+1}.xml`,sheetXML(cols,datasets[i],name));});ct.push('</Types>');set('[Content_Types].xml',ct.join(''));
 set('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
 const names=exportColumns.map(([n],i)=>`<sheet name="${esc(n)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('');
 set('xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${names}</sheets></workbook>`);
 set('xl/_rels/workbook.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${exportColumns.map(([name],i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId${exportColumns.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
 set('xl/styles.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00;[Red](#,##0.00)"/></numFmts><fonts count="2"><font><sz val="10"/><color rgb="FF27384E"/><name val="Aptos"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Aptos"/></font></fonts><fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFCE8E6"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF183153"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="2" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="3" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
 // Currency values on highlighted rows use filled currency styles.
 const bytes=await zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}});return bytes;
}
$('export').addEventListener('click',async()=>{if(!state)return;try{$('export').disabled=true;setMsg('Generating six-sheet Excel workbook…');const blob=await buildExcel();const u=URL.createObjectURL(blob);const a=document.createElement('a');const now=new Date(),stamp=[now.getFullYear(),String(now.getMonth()+1).padStart(2,'0'),String(now.getDate()).padStart(2,'0')].join('')+'_'+[now.getHours(),now.getMinutes(),now.getSeconds()].map(x=>String(x).padStart(2,'0')).join('');a.href=u;a.download=`Consolidated_${stamp}.xlsx`;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),30000);setMsg('Report generated. Save the download to the CEF Consolidated shared folder.','ok');}catch(e){setMsg('Export failed: '+e.message,'error');}finally{$('export').disabled=false;}});
// Automated test hook is intentionally non-UI and never sends file content outside browser.
window.__arcusTest={readExcel,readTier,readStatement,reconcile,buildExcel,getState:()=>state};
