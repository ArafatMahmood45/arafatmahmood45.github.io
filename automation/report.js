const el=id=>document.getElementById(id), val=id=>el(id).value.trim(),show=(id,t)=>el(id).textContent=t
const sample=[['Date','Store','SKU','Units','Price','Cost','Stock','Minimum'],['2027-01-12','Market','Linen',30,50,30,4,6],['2027-01-12','Harbour','Oak',20,60,35,11,5],['2027-01-12','Park','Cedar',20,36,19,2,3]]
function download(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3000)}
async function template(){let b=new ExcelJS.Workbook(),s=b.addWorksheet('Daily');s.addRows(sample);s.columns.forEach(c=>c.width=18);s.getRow(1).font={bold:true};download(new Blob([await b.xlsx.writeBuffer()]),'daily.xlsx')}
function retail(rows){
let data=new Map(),duplicates=0
for(let [i,r] of rows.entries()){
if(r.length!==8||Array.from(r).some(v=>v==null||!String(v).trim()||typeof v==='object'&&!(v instanceof Date)))throw Error('Incomplete or formula row '+(i+2)+'. Use values only.')
let [day,s,k,...numbers]=r.map(v=>v instanceof Date?v.toISOString().slice(0,10):String(v).trim())
if(!/^\d{4}-\d\d-\d\d$/.test(day)||new Date(day).toISOString().slice(0,10)!==day||numbers.some((v,n)=>!(/^\d+(\.\d{1,2})?$/.test(v))||![1,2].includes(n)&&!Number.isInteger(+v)||+v>1e8))throw Error('Check date or amounts in row '+(i+2))
let key=JSON.stringify([day,s,k].map(x=>x.toLowerCase())),signature=numbers.map(Number).join(',')
if(data.has(key)){if(data.get(key).signature!==signature)throw Error('Conflicting totals for '+s+' / '+k+' on '+day);duplicates++;continue}
let [u,p,c,q,m]=numbers.map(Number),sales=u*Math.round(p*100),profit=sales-u*Math.round(c*100)
data.set(key,{day,s,k,sales,profit,q,m,signature})}
if(!data.size)throw Error('No rows')
let all=[...data.values()],day=all.map(x=>x.day).sort().pop(),daily=all.filter(x=>x.day===day),sum=(arr,f)=>arr.reduce((a,r)=>a+r[f],0),money=x=>new Intl.NumberFormat('en-CA',{style:'currency',currency:val('currency')}).format(x/100)
let sales=sum(daily,'sales'),profit=sum(daily,'profit'),low=daily.filter(x=>x.q<=x.m)
draw(daily);let stores=[...new Set(daily.map(r=>r.s))].map(s=>s+'   '+money(sum(daily.filter(r=>r.s===s),'sales')))
el('stats').replaceChildren()
for(let [label,v] of [['Revenue',money(sales)],['Gross profit',money(profit)],['Low stock',low.length]]){
let box=document.createElement('article');box.textContent=label;let h=document.createElement('h3');h.textContent=v;box.append(h);el('stats').append(box)}
show('result',['Daily management report • '+day+' • '+val('currency'),'Revenue '+money(sales)+'  |  Gross profit '+money(profit),'Gross margin '+(sales?(100*profit/sales).toFixed(1)+'%':'N/A'),'','Sales by store',...stores,'','Reorder review',...low.map(r=>r.s+' / '+r.k+' — '+r.q+' left, minimum '+r.m),low.length?'':'No low stock.','Latest date only. '+daily.length+' rows included, '+duplicates+' repeats skipped, '+(all.length-daily.length)+' older rows excluded.'].join('\n'))
}
async function loadFiles(){
el('bars').replaceChildren();el('stats').replaceChildren();show('result','Checking files…')
try{lock(true);let rows=[],files=[...el('book').files];if(files.length>5)throw Error('Choose up to five files.');if(!files.length)throw Error('Select a workbook first.')
for(let f of files){if(f.size>3000000)throw Error('3 MB maximum per file');let b=new ExcelJS.Workbook();await b.xlsx.load(await f.arrayBuffer());let list=b.worksheets[0].getSheetValues().slice(1).filter(Boolean).map(r=>r.slice(1));if(list.shift()?.join()!==sample[0].join())throw Error('Check column names against template.');rows.push(...list)}
retail(rows);lock(false)}catch(e){lock(true);show('result','Report withheld. '+e.message)}}
function lock(state){el('save').disabled=el('draft').disabled=state}
function draw(rows){
 const totals=new Map()
 for(const r of rows) totals.set(r.s,(totals.get(r.s)||0)+r.sales)
 el('bars').replaceChildren()
 for(const [name,n] of totals){
  const row=document.createElement('div'), bar=document.createElement('progress')
  bar.max=Math.max(1,...totals.values());bar.value=n;bar.setAttribute('aria-label',name)
  row.append(name,bar,(n/100).toLocaleString('en-CA',{style:'currency',currency:val('currency')}))
  el('bars').append(row)
 }
}
function example(){
 show('mode','Sample • Market sells Linen at 50 per unit with a unit cost of 30. Reorder at 6 or fewer. Currency labels do not convert values.')
 if(['units','stock'].some(id=>!val(id)||!el(id).validity.valid)){
  lock(true);el('stats').replaceChildren();el('bars').replaceChildren()
  return show('result','Enter whole numbers between 0 and 99,999.')
 }
 const rows=sample.slice(1).map(r=>r.slice())
 rows[0][3]=val('units');rows[0][6]=val('stock')
 retail(rows);lock(false)
}
for(const id of ['units','stock','currency'])el(id).oninput=example
el('reset').onclick=()=>{el('units').value=30;el('stock').value=4;el('currency').value='CAD';el('book').value='';example()}
el('template').onclick=template
el('refresh').onclick=async()=>{show('mode','File mode • Editing the sample controls returns to the example.');await loadFiles()}
el('save').onclick=()=>download(new Blob([el('result').textContent]),'daily-report.txt')
el('draft').onclick=()=>location.href='mailto:?subject=Daily%20report&body='+encodeURIComponent(el('result').textContent)
example()
