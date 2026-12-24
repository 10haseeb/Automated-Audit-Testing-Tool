import fs from 'node:fs'
import {createRequire} from 'node:module'
import {pathToFileURL} from 'node:url'
const library = process.env.AUDIT_NODE ?
  pathToFileURL(createRequire(process.execPath).resolve('@oai/artifact-tool')).href : '@oai/artifact-tool'
const {Workbook, SpreadsheetFile} = await import(library)
const d = JSON.parse(fs.readFileSync(0,'utf8')), c = d.cfg
const book=Workbook.create(), navy='#102B45',teal='#00786F',muted='#476477',slate='#EDF3F6',mist='#F6F9FA',white='#FFFFFF',mint='#E8F6F2'
const cash='"$"#,##0.00;[Red]("$"#,##0.00);"$0.00"', pct='0.0%', cols='BCDEFGHIJKLM'
const cad=x=>x.toLocaleString('en-CA',{style:'currency',currency:'CAD'})
const rate=x=>(x*100).toFixed(1)+'%'
let s,n
const at=addr=>s.getRange(addr)
const cell=(value,width,options={})=>({value,width,...options})
const num=(x,w=2)=>cell(x,w,{fmt:cash,align:'right',bold:true})
const share=(x,w=2)=>cell(x,w,{fmt:pct,align:'right'})
const right=(x,w)=>cell(x,w,{align:'right'})
const tag=(x,w)=>cell(x,w,{bold:true,color:teal})
function row(parts,height=30,style={}){
  n++
  const rng=at('B'+n+':M'+n)
  rng.format.rowHeight=height
  rng.format.fill=style.bg||white
  let i=0
  for(const part of parts){
    const f={size:11,color:navy,...style,...part}
    const addr=cols[i]+n
    const r=at(addr+':'+cols[i+f.width-1]+n)
    if(f.width>1) r.merge()
    if(f.formula) at(addr).formulas=[[f.formula]]
    else if(f.value!=null) at(addr).values=[[f.value]]
    if(f.fmt)at(addr).setNumberFormat(f.fmt)
    r.format.font={name:'Calibri',size:f.size,bold:!!f.bold,color:f.color}
    r.format.wrapText=true
    r.format.verticalAlignment='center'
    r.format.horizontalAlignment=f.align||'left'
    i+=f.width
  }
  if(i!==12 && parts.length)throw Error('Check grid '+s.name+' '+n+' '+i)
}
const gap=(h=10)=>row([],h)
const line=(str,h=26,style={})=>row([cell(str,12)],h,style)
const header=parts=>row(parts,25,{bg:slate,color:muted,bold:true,size:10})
const section=(id,title,caption='')=>{
  gap(13)
  row([cell(id+'    '+title,8,{size:16,bold:true}),cell(caption,4,{align:'right',size:10,bold:true,color:teal})],32)
}
const note=(key,body,h=36,bg=white)=>row([tag(key,3),cell(body,9)],h,{bg})
function kpis(list){
  gap(11)
  row(list.map(a=>cell(a[0],12/list.length)),20,{size:11,bold:true,color:muted})
  row(list.map(([_,v,fmt],i)=>cell(v,12/list.length,{fmt,color:i===0?teal:navy})),42,{bold:true,size:25})
}
function sheet(name,title,subtitle,widths=Array(12).fill(12)){
  s=book.worksheets.add(name);s.showGridLines=false;n=0
  at('A1').format.columnWidth=3
  widths.forEach((x,i)=>at(cols[i]+'1').format.columnWidth=x)
  gap(10)
  row([cell('NORTHBANK PACK SUPPLY INC.     /     '+name.toUpperCase(),8),right(c.end+'     /     CAD     /     0'+book.worksheets.items.length,4)],20,{color:teal,bold:true,size:10})
  line(title,43,{size:25,bold:true})
  line(subtitle,29,{color:muted,size:12})
  s.freezePanes.freezeRows(2)
}

sheet('Executive Summary','Year-end audit review','Automated screening of an Ontario wholesaler reporting under ASPE. Supporting documents have yet to be examined.',[12,12,11,11,1,44,1,1,10,10,13,13])
kpis([['Potential exceptions',d.leads.length],['Overall materiality',c.om,cash],['Sales invoices selected',d.rows.length+' of '+d.posted]])
section('01','Potential misstatements','Gross amounts by category')
const first=n+1
for(const [label,count,value] of d.categories){
  row([cell(label,4,{bold:true}),cell(null,1),cell(value,1,{fmt:';;;'}),right(count+' '+(count===1?'item':'items'),3),num(value,3)],21)
  gap(6)
}
if(n>=first)s.conditionalFormattings.add({range:'G'+first+':G'+(n-1),rule:{
  type:'dataBar',color:teal,gradient:false,showValue:false,minLength:0,maxLength:100,
  thresholds:[{type:'num',value:0},{type:'max'}]}})
line('Amounts are unconfirmed. Assess each item separately before proposing an adjustment.',25,{size:10,color:muted})
section('02','Automated procedures','Register and ledger populations overlap')
header([cell('Procedure',4),cell('What the screen compared',4),right('Records',2),right('Flags',2)])
const scopes=['Approval, timing and account combinations','Supplier, invoice number, amount and date','Delivery and revenue recognition dates','Receipt and payable recognition dates']
d.labels.forEach((name,i)=>row([cell(name,4,{bold:true}),cell(scopes[i],4),right(d.volume[i],2),cell(d.leads.filter(x=>x[0]===i+1).length,2,{color:teal,align:'right',bold:true})],26,{bg:i%2?mist:white}))
gap()
line('Sales selection covers '+rate(d.selected/d.total)+' of recorded revenue. Vouch the full population, including the '+d.omitted.length+' remaining invoices worth '+cad(d.total-d.selected)+'.',35,{bold:true})
line('Journal counts exclude opening balances. No misstatement has been confirmed and no audit opinion is expressed.',25,{color:muted,size:10})

sheet('Audit Planning','Audit strategy','Owner-managed distribution business with one warehouse, bulk deliveries and delivery-based revenue recognition.')
section('01','Risk','High risk of material misstatement')
header([cell('Client circumstances',4),cell('Risk',4),cell('Financial statement impact',4)])
const risks=[
 ['The owner can override approvals.','Routine repairs may be capitalized.','Equipment and earnings overstated.'],
 ['Sales targets coincide with year-end deliveries.','Invoices may be recorded before acceptance or after close.','Revenue and receivables in the wrong period.'],
 ['Supplier references vary in format.','One delivery may be billed twice.','Purchases overstated or cash paid twice.'],
 ['Goods arrive before supplier invoices.','Unbilled receipts may escape accrual.','Payables and cost of sales understated.']]
risks.forEach((a,i)=>row(a.map(t=>cell(t,4)),40,{bg:i%2?mist:white}))
section('02','Approach','Primarily substantive')
note('Control reliance','Walk through a journal, sale and receipt. Approval controls remain untested, so obtain independent evidence for each significant risk.')
note('Year-end work','Reduce detection risk through inventory count observation, two-way cut-off testing and senior review of manual adjustments.')
section('03','Materiality','CAS 320   /   CAS 450')
header([cell('Measure',3),cell('Basis',2),right('Rate',1),right('Amount',2),cell('   Planning judgment',4)])
row([cell('Benchmark',3),cell(c.benchmark,2),cell(null,1),num(c.base),cell(c.benchmark==='Pre-tax income'?'   Two profitable years support an earnings benchmark for owners.':'   Confirm the revised basis meets user needs.',4)],45)
const base=n
const levels=[
 ['Overall materiality','Benchmark','A modest share reflects owner sensitivity to changes in profit.'],
 ['Performance materiality','Overall','Allow a '+rate(1-c.rates[1])+' margin for aggregate errors given untested controls and override risk.'],
 ['Clearly trivial threshold','Overall','Use a low threshold because small invoice errors can recur.']]
levels.forEach(([title,basis,why],i)=>{
  const formula='=ROUND(H'+(base+(i?1:0))+'*G'+(n+1)+',2)'
  row([cell(title,3,{bold:true}),cell(basis,2),share(c.rates[i],1),cell(null,2,{formula,fmt:cash,bold:true,align:'right'}),cell('   '+why,4)],47,{bg:i===0?mint:i===1?white:mist})
})
line('Revisit materiality after adjustments. Accumulate doubtful differences regardless of size and assess errors individually and together.',33,{size:10,color:muted})
section('04','Procedures','Evidence to obtain')
;['Vouch manual additions to vendor invoices and authorization logs. Check whether expenditure qualifies for capitalization.',
'Match vouchers to orders, receipts and payments. Confirm disputed balances with suppliers.',
'Vouch sales to signed receipts and trace delivery logs back to invoices within '+c.days+' days either side of year-end.',
'Trace subsequent payments and unmatched receipts to December accruals. Check January reversals.',
'Agree quantities to signed deliveries, verify contract prices and recalculate invoice totals.'].forEach((text,i)=>note(d.labels[i]??'Sales selection',text,35))
const tests=[
 ['Owner override could conceal operating expenses in asset additions.','Equipment and office expense','Classification, occurrence and accuracy',
 'Vouch manual additions to invoices, the asset register and approvals. Determine whether the work increases service potential or maintains existing capacity.',
 d.manual+' manual journals. '+d.significant+' entries met the size threshold. Size alone does not indicate an error.',
 'If repairs were capitalized, debit expense, credit equipment and reassess depreciation. Investigate missing approvals.'],
 ['Reference variations could conceal a duplicate purchase or payment.','Purchases and cash disbursements','Occurrence and accuracy',
 'Vouch each pair to the original order, supplier invoice and receiving slip. Compare bank debits with supplier statements and subsequent credits.',
 'Compared normalized references and checked equal amounts invoiced within '+c.gap+' days by the same supplier.',
 'Verify distinct deliveries. Reverse any duplicate purchase and assess recovery of a second payment.'],
 ['Sales targets may encourage early recognition. Late processing may also omit December deliveries.','Sales and trade receivables','Cut-off, occurrence and completeness',
 'Vouch recorded sales to signed delivery slips. Trace independent delivery logs to invoices and the ledger. Verify customer acceptance under the contract.',
 'Compared recognition with delivery across the full register, including January postings.',
 'If confirmed, reverse early sales and record omitted sales with receivables. Reconcile inventory and cost of sales.'],
 ['Goods may enter the year-end count before the corresponding liability is recorded.','Trade payables, purchases and inventory','Completeness and cut-off',
 'Trace December receipts and subsequent bank payments to supplier invoices and accruals. Verify transfer terms and compare receipt dates with count sheets.',
 d.subsequent+' payments followed year-end. Flagged goods arrived before year-end and were recorded after close.',
 'If an accrual is missing, record the payable and purchase. Reconcile cost of sales and prevent double recording in January.']]
sheet('Audit Testing','Transaction testing','Register screens identify items for review. Conclusions require independent evidence.')
tests.forEach(([risk,account,assertion,procedure,result,conclusion],i)=>{
  const cases=d.leads.filter(x=>x[0]===i+1)
  section('WP 0'+(i+1),d.labels[i],d.volume[i]+' screened     /     '+cases.length+' flagged')
  note('Risk',risk,32)
  row([tag('Account',2),cell(account,4),tag('Assertion',2),cell(assertion,4)],36,{bg:mist})
  note('Planned procedure',procedure,47)
  note('Automated results',result,37)
  const labels=[['Reference','Posting date','Time','Approval','Amount'],['Voucher pair','Supplier','Invoice','Receipt','Potential repeat'],['Invoice','Customer','Delivered','Recognized','Net sales'],['Voucher','Supplier','Received','Recognized','Net purchase']][i]
  header([cell(labels[0],2),cell(labels[1],4),cell(labels[2],2),cell(labels[3],2),right(labels[4],2)])
  for(const x of cases){
    const [a,b,f]=d.detail[x[2]]
    row([cell(x[2],2,{bold:true}),cell(a,4),cell(b,2),cell(f,2),num(x[8]??x[5])],31)
  }
  note('Conclusion pending',cases.length?conclusion:'Corroborate register completeness before concluding.',41,mint)
  if(i<3)gap(15)
})

sheet('Audit Sampling','Sales invoice selection','Population reconciled to the ledger. One sampling unit is one invoice recognized during '+c.end.slice(0,4)+'.')
const left=d.posted-d.nt
kpis([['Posted invoices',d.posted],['Selected invoices',d.rows.length],['Sales value selected',d.selected/d.total,pct]])
section('01','Selection summary','Shares of the posted population')
header([cell('Selection',3),right('Invoices',2),right('Amount',3),right('Count share',2),right('Value share',2)])
const summary=[['Population',d.posted,d.total],['Targeted',d.nt,d.target],['Random',d.nr,d.random],['Total selected',d.rows.length,d.selected],['Unselected',d.omitted.length,d.total-d.selected]]
summary.forEach(([key,count,value],i)=>row([cell(key,3,{bold:true}),right(count,2),num(value,3),share(count/d.posted),share(value/d.total)],28,{bg:i===3?mint:i%2?mist:white}))
section('02','Why '+d.rows.length+' of '+d.posted+' invoices were selected','CAS 530')
note('Targeted items',d.high_count+' invoices met the initial upper-quartile threshold of '+cad(c.high)+'. Cut-off risk added '+(d.nt-d.high_count)+' more. Evaluate specific items separately.')
note('Random sample','The '+rate(c.probability)+' inclusion target applied to '+left+' remaining items gives '+d.nr+' selections after rounding up and applying the minimum of '+c.size+'. Draw without replacement from sorted IDs using seed '+c.seed+'.',44)
note('Judgment','Sales pressure, limited error history and untested approvals favour broad coverage. One unsupported invoice could be material. Selection does not provide audit assurance.',44)
note('Recommendation',d.omitted.length?'Vouch all '+d.posted+' invoices. The '+d.omitted.length+' remaining ('+d.omitted.join(', ')+') total '+cad(d.total-d.selected)+'. Check delivery, customer approval, price and quantity.':'Vouch every invoice to delivery records and approved prices.',46,mint)
line('No errors projected. Evaluate actual differences if all invoices are tested. Otherwise project only confirmed sample errors to the residual population.',35,{color:muted,size:10})
for(const type of ['Targeted','Residual random']){
  const items=d.rows.filter(x=>x[4]===type)
  section(type==='Targeted'?'03':'04',type==='Targeted'?'Targeted invoices':'Random sample',items.length+' invoices')
  header([cell('Invoice',2),cell('Customer',3),cell('Recognition',2),right('Net sales',2),cell('    Selection basis',3)])
  for(const [id,name,date,value,kind,reason] of items)
    row([cell(id,2),cell(name,3),cell(Date.parse(date)/86400000+25569,2,{fmt:'dd mmm yyyy'}),num(value),cell('    '+(kind==='Targeted'?reason:'Random draw'),3)],23,{bg:n%2?white:mist})
}

sheet('Audit Findings','Exception register','All amounts are potential misstatements. Verify source documents and management responses before proposing adjustments.')
section('01','Open findings',d.leads.length+' exceptions   /   None confirmed')
header([cell('Reference',2),cell('Accounts',2),right('Amount',2),cell('   Possible impact',2),cell('Evidence',2),cell('Auditor action',2)])
for(const [test,,ref,jid,date,,reason,effect,value] of d.leads){
  const early=date<=c.end
  const evidence=d.evidence[ref]
  const [account,impact,proof,action]=[
    ['Equipment and office expense',value?'Assets and profit overstated':'Missing approval',jid+' approval log and invoice','Expense any repairs and review depreciation.'],
    ['Purchases and cash','Duplicate cost or payment',evidence+' and bank debits','Verify deliveries. Reverse repeats and recover excess cash.'],
    ['Sales and receivables',early?'Revenue overstated':'Revenue understated','Signed '+evidence+' and sales terms',early?'Verify January delivery. Reverse premature sales.':'Verify December delivery. Record omitted sales.'],
    ['Payables and purchases','Liabilities understated',evidence+' and accrual list','Accrue missing liabilities. Check cost of sales.']
  ][test-1]
  row([tag(ref,2),cell(account,2),num(value),cell('   '+impact,2),cell(proof,2),cell(action,2)],68,{bg:n%2?mist:white})
}
section('02','Control observations','Confirm causes with management')
header([cell('Weakness or indicator',4),cell('Implication',4),cell('Recommendation',4)])
const wir=[
 ['Manual posting lacks recorded approval.','Ineligible costs could inflate earnings.','Require independent approval of asset reclassifications. Review overrides monthly.'],
 ['Multiple vouchers reference one receipt.','A supplier may be paid twice.','Block repeated supplier references after removing punctuation. Investigate reused receipts.'],
 ['Delivery and posting dates cross year-end.','Sales may fall in the wrong period.','Reconcile signed delivery logs and invoices in both directions at each close.'],
 ['December receipts appear in January postings.','Year-end accruals may omit liabilities.','Reconcile unmatched receipts to vendor statements before closing payables.']]
wir.forEach((items,i)=>{
  if(d.leads.some(x=>x[0]===i+1&&(i!==0||x[6].includes('Missing approval'))))
    row(items.map(x=>cell(x,4)),57,{bg:i%2?mist:white})
})
book.recalculate()
await (await SpreadsheetFile.exportXlsx(book)).save('Audit Report.xlsx')
