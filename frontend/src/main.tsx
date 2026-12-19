import React,{useEffect,useRef,useState} from 'react'
import {createRoot} from 'react-dom/client'
import * as E from 'echarts/core'
import type { EChartsOption } from 'echarts'
import {BarChart,LineChart} from 'echarts/charts'
import {AriaComponent,GridComponent,LegendComponent,TooltipComponent} from 'echarts/components'
import {CanvasRenderer} from 'echarts/renderers'
E.use([BarChart,LineChart,AriaComponent,GridComponent,LegendComponent,TooltipComponent,CanvasRenderer])
import './style.css'
import {MonthlyReview} from './monthly-review'
import type {ReviewData} from './monthly-review'
type Entry={id?:number|null;day:string;kind:string;name:string;cents:number;currency:string;category:string;payment:string;note:string}
type Figures={month:string;opening:number;income:number;spending:number;closing:number;savings:number|null}
type Budget={category:string;limit:number|null;spent:number;remaining:number|null}
type Dash={current:Figures;previous:Figures;history:Figures[];categories:[string,number][];merchants:[string,number][];payments:[string,number][];budgets:Budget[]}
type Status={excel:string;undo:boolean}
type Boot=Status&{month:string;currency:string;currencies:string[];categories:string[];payments:string[];model:string;report:string;warning:string}
type PassRow={page:number;day:string;entry:Entry|null;issues:string[];skipped:boolean;status:string;pair:number|null;candidates:Entry[]}
type Answer={answer:string;ids:number[];filters:Record<string,unknown>|null}
type Filters={month:string;currency:string;category:string;kind:string;search:string;payment:string;merchant:string;ids:number[]|null}
type Editor={entry:Entry;private?:boolean;save:(entry:Entry)=>void}
declare global{interface Window{pywebview?:{api:{call(op:string,body:unknown):Promise<{ok:boolean;value?:unknown;error?:string}>}}}}
const tabs=['Dashboard','Transactions','Log','Ask','Budgets','Monthly review','Passbook','Settings'] as const
type Page=typeof tabs[number]
const empty:Filters={month:'',currency:'',category:'',kind:'',search:'',payment:'',merchant:'',ids:null}
const titles:Record<Page,string>={Dashboard:'Cash flow, spending patterns, and where your money went.',Transactions:'Find and manage entries in your local ledger.',Log:'Turn a plain-language note into ledger entries.',Ask:'Explore your ledger and refine the answer with a follow-up.',Budgets:'Recurring monthly limits by category and currency.','Monthly review':'Check the ledger and see what changed this month.',Passbook:'Compare a local bank PDF with your ledger before importing.',Settings:'Local model, display, and Excel controls.'}
const money=(n:number,code:string)=>new Intl.NumberFormat(code==='INR'?'en-IN':'en',{style:'currency',currency:code}).format(n/100)
const monthName=(m:string)=>new Intl.DateTimeFormat('en',{month:'short',year:'numeric'}).format(new Date(m+'-01T12:00:00'))
const today=()=>new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10)
async function api<T>(op:string,body:unknown={}):Promise<T>{
 const b=window.pywebview?.api;if(!b)throw Error('Desktop connection unavailable.')
 const r=await b.call(op,body);if(!r.ok)throw Error(r.error||'Operation failed.');return r.value as T
}
function Select({label,value,values,set,all}:{label:string;value:string;values:string[];set:(s:string)=>void;all?:string}){
 return <label>{label}<select value={value} onChange={e=>set(e.target.value)}>{all&&<option value="">{all}</option>}{values.map(v=><option key={v}>{v}</option>)}</select></label>
}
function Chart({option,motion,title,select}:{option:EChartsOption;motion:boolean;title:string;select:(name:string,series?:string)=>void}){
 const el=useRef<HTMLDivElement>(null), chart=useRef<E.ECharts|null>(null), fn=useRef(select);fn.current=select
 useEffect(()=>{if(!el.current)return;const c=E.init(el.current);chart.current=c;const o=new ResizeObserver(()=>c.resize());o.observe(el.current);c.on('click',p=>fn.current(p.name,p.seriesName));return()=>{o.disconnect();c.dispose();chart.current=null}},[])
 useEffect(()=>{chart.current?.setOption({...option,animation:motion,animationDurationUpdate:230},true)},[option,motion])
 return <div className="chart" ref={el} role="img" aria-label={title}/>
}
function EntryForm({editor,boot,close,busy}:{editor:Editor;boot:Boot;close:()=>void;busy:string}){
 const [e,set]=useState(editor.entry),[amt,setAmt]=useState(e.cents?(e.cents/100).toFixed(2):'')
 const field=(key:keyof Entry,value:string)=>set(old=>({...old,[key]:value}))
 return <div className="shade"><form className="dialog" role="dialog" aria-modal="true" aria-label="Transaction details" onSubmit={ev=>{
  ev.preventDefault();const [n,d='']=amt.split('.');editor.save({...e,cents:Number(n)*100+Number(d.padEnd(2,'0')),note:editor.private?'':e.note})
 }}><h2>Transaction details</h2><div className="form">
 <label>Merchant or source<input autoFocus required value={e.name} onChange={ev=>field('name',ev.target.value)}/></label>
 <Select label="Type" value={e.kind} values={['expense','income']} set={v=>set(old=>({...old,kind:v,category:v==='expense'?old.category||'OTHERS':'',payment:v==='expense'?old.payment||'Unknown':''}))}/>
 <label>Date<input required type="date" value={e.day} onChange={ev=>field('day',ev.target.value)}/></label>
 <label>Amount<input required inputMode="decimal" pattern={'[0-9]+(\\.[0-9]{1,2})?'} value={amt} onChange={ev=>setAmt(ev.target.value)}/></label>
 <label>Currency<input required pattern="[A-Z]{3}" value={e.currency} maxLength={3} onChange={ev=>field('currency',ev.target.value.toUpperCase())}/></label>
 {e.kind==='expense'&&<><Select label="Category" value={e.category} values={boot.categories} set={v=>field('category',v)}/><Select label="Payment" value={e.payment} values={boot.payments} set={v=>field('payment',v)}/></>}
 {!editor.private&&<label>Note<textarea value={e.note} maxLength={3000} onChange={ev=>field('note',ev.target.value)}/></label>}
 </div><div className="actions"><button type="button" onClick={close}>Cancel</button><button className="primary" disabled={!!busy}>Save details</button></div></form></div>
}
function App(){
 const [boot,B]=useState<Boot|null>(null),[page,P]=useState<Page>('Dashboard'),[status,S]=useState<Status|null>(null)
 const [month,M]=useState(''),[currency,C]=useState(''),[dash,D]=useState<Dash|null>(null),[rows,R]=useState<Entry[]>([])
 const [busy,U]=useState(''),[error,X]=useState(''),[message,H]=useState(''),working=useRef(false)
 const [motion,V]=useState(()=>localStorage.getItem('motion')!=='off'&&!matchMedia('(prefers-reduced-motion: reduce)').matches)
 const [filters,F]=useState<Filters>(empty),[offset,O]=useState(0),[sort,T]=useState('newest')
 const [note,N]=useState(''),[auto,Auto]=useState(()=>localStorage.getItem('auto')!=='off'),[draft,Dr]=useState<Entry[]>([]),[warning,W]=useState('')
 const [question,Q]=useState(''),[answers,A]=useState<{question:string;value:Answer}[]>([])
 const [pass,Pass]=useState<PassRow[]>([]),[selection,Sel]=useState<number|null>(null),[approved,Ap]=useState<number[]>([])
 const [editor,Edit]=useState<Editor|null>(null),[budget,Limit]=useState<{category:string;amount:string}|null>(null)
 const [review,Review]=useState<ReviewData|null>(null)
 async function work(label:string,fn:()=>Promise<void>){if(working.current)return;working.current=true;U(label);X('');H('');try{await fn()}catch(e){X((e as Error).message)}finally{U('');working.current=false}}
 async function refresh(){const all=await api<Entry[]>('transactions');R(all);B(old=>old?{...old,currencies:[...new Set([old.currency,...all.map(e=>e.currency)])].sort()}:old);S(await api<Status>('status'))}
 useEffect(()=>{let started=false;const init=()=>{if(started)return;started=true;void work('Opening your ledger',async()=>{const d=await api<Boot>('bootstrap');B(d);S(d);M(d.month);C(d.currency);if(d.warning)H(d.warning);await refresh()})}
 window.addEventListener('pywebviewready',init);if(window.pywebview?.api)init();return()=>window.removeEventListener('pywebviewready',init)},[])
 useEffect(()=>{if(!month||!currency)return;let active=true;api<Dash>('dashboard',{month,currency}).then(v=>{if(active)D(v)}).catch(e=>{if(active)X(e.message)});return()=>{active=false}},[month,currency,rows])
 useEffect(()=>{
   if(page!=='Monthly review'||!month||!currency)return
   let active=true
   Review(null)
   api<ReviewData>('review',{month,currency}).then(value=>{if(active)Review(value)}).catch(e=>{if(active)X(e.message)})
   return()=>{active=false}
 },[page,month,currency,rows])
 useEffect(()=>{if(!boot)return;const id=setInterval(()=>{if(!working.current)void api<Status>('status').then(S).catch(()=>{})},15000);return()=>clearInterval(id)},[Boolean(boot)])
 useEffect(()=>{document.documentElement.dataset.motion=motion?'on':'off';localStorage.setItem('motion',motion?'on':'off')},[motion])
 function filter(changes:Partial<Filters>){F(old=>({...old,...changes}));O(0)}
 function drill(next:Partial<Filters>){F({...empty,month,currency,...next});O(0);P('Transactions')}
 function blank():Entry{return {day:today(),kind:'expense',name:'',cents:0,currency:currency||'INR',category:'OTHERS',payment:'Unknown',note:''}}
 function edit(entry:Entry){Edit({entry,save:value=>void work('Saving transaction',async()=>{S(await api<Status>('save',{entries:[value]}));Edit(null);await refresh();H('Transaction saved.')})})}
 async function saveDraft(values:Entry[]){S(await api<Status>('save',{entries:values,draft:true}));Dr([]);N('');await refresh();H(values.length+' transactions saved.')}
 async function parse(){await work('Reading note with local Ollama',async()=>{const d=await api<{entries:Entry[];warning:string}>('parse',{text:note});W(d.warning);if(auto&&!d.warning)await saveDraft(d.entries);else Dr(d.entries)})}
 async function ask(){await work('Querying your ledger',async()=>{const text=question.trim(),value=await api<Answer>('ask',{text,month,currency});A(old=>[...old,{question:text,value}]);Q('')})}
 async function savePass(){await work('Importing approved rows',async()=>{const confirmed=approved.filter(i=>pass[i].status!=='No match found');if(confirmed.length&&!window.confirm('Add these rows despite possible matches or review notes?'))return;const r=await api<Status&{count:number}>('passbook_save',{approved,confirmed});S(r);Pass([]);Ap([]);Sel(null);await refresh();H(r.count+' passbook transactions imported.')})}
 const filtered=rows.filter(e=>(!filters.month||e.day.startsWith(filters.month))&&(!filters.currency||e.currency===filters.currency)&&(!filters.category||e.category===filters.category)&&(!filters.kind||e.kind===filters.kind)&&(!filters.payment||e.payment===filters.payment)&&(!filters.merchant||e.name===filters.merchant)&&(!filters.ids||filters.ids.includes(e.id||-1))&&[e.day,e.name,e.category,e.payment,e.currency,e.note,e.kind].join(' ').toLowerCase().includes(filters.search.toLowerCase()))
 filtered.sort((a,b)=>sort==='amount'?b.cents-a.cents:sort==='oldest'?a.day.localeCompare(b.day):b.day.localeCompare(a.day))
 if(!boot)return <div className="splash"><b>ET</b><h1>Expense Tracker</h1><p>{error||busy||'Connecting to your local ledger…'}</p></div>
 const cash=(n:number)=>money(n,currency)
 const base:EChartsOption={aria:{enabled:true},tooltip:{trigger:'axis',valueFormatter:v=>cash(Number(v))}}
 const axes={axisLabel:{formatter:(v:number)=>Intl.NumberFormat('en',{notation:'compact'}).format(v/100)},splitLine:{lineStyle:{color:'#e7edf4'}}}
 const flow:EChartsOption=dash?{...base,color:['#087b69','#c96549','#4f62d0'],legend:{top:4},grid:{left:8,right:15,top:38,bottom:8,containLabel:true},xAxis:{type:'category',data:dash.history.map(h=>monthName(h.month))},yAxis:{type:'value',...axes},series:[{name:'Income',type:'bar',barMaxWidth:20,data:dash.history.map(h=>h.income)},{name:'Spending',type:'bar',barMaxWidth:20,data:dash.history.map(h=>h.spending)},{name:'Closing balance',type:'line',smooth:true,data:dash.history.map(h=>h.closing)}]}:{}
 const expenses:EChartsOption=dash?{...base,grid:{left:3,right:25,top:5,bottom:5,containLabel:true},xAxis:{type:'value',...axes},yAxis:{type:'category',inverse:true,data:dash.categories.map(x=>x[0])},series:[{type:'bar',barMaxWidth:18,data:dash.categories.map((x,i)=>({value:x[1],itemStyle:{color:['#188873','#5369bd','#b1744d','#8662aa','#3f83a7'][i%5],borderRadius:[0,5,5,0]}}))}]}:{}

 const period=<div className="period"><label>Month<input type="month" value={month} onChange={e=>{if(e.target.value)M(e.target.value)}}/></label><Select label="Currency" value={currency} values={boot.currencies} set={C}/></div>
 return <div className="app"><aside><div className="brand"><b>ET</b><strong>Expense<br/>Tracker</strong></div><nav aria-label="Main navigation">{tabs.map((name,i)=><button key={name} aria-current={page===name?'page':undefined} className={page===name?'active':''} onClick={()=>{X('');P(name)}}><span aria-hidden>{['◈','≡','＋','◇','◎','✓','▤','⚙'][i]}</span>{name}</button>)}</nav><button className="report" onClick={()=>work('Opening Excel',async()=>{await api('open_report')})}>Open Excel report　↗</button></aside>
 <main><header><div><h1>{page==='Passbook'?'Reconcile passbook':page}</h1><p>{titles[page]}</p></div>{['Dashboard','Budgets','Ask','Monthly review'].includes(page)&&period}</header>
 {error&&<div className={'alert '+(editor||budget?'float':'')} role="alert">{error}<button onClick={()=>X('')} aria-label="Dismiss error">×</button></div>}
 {page==='Dashboard'&&dash&&<>
 <div className="metrics">{([['Opening balance',dash.current.opening,''],['Income',dash.current.income,'positive'],['Spending',dash.current.spending,'negative'],['Closing balance',dash.current.closing,'focus']] as [string,number,string][]).map(([name,v,tone])=><section className={'metric '+tone} key={name}><span>{name}</span><strong>{cash(v)}</strong>{name==='Closing balance'&&<small>Carried into next month</small>}</section>)}<section className="metric"><span>Savings rate</span><strong>{dash.current.savings===null?'—':(dash.current.savings*100).toFixed(1)+'%'}</strong></section></div>
 <div className="chart-grid"><section className="panel"><h2>Cash flow</h2><p>Income, spending, and closing balance over 12 months</p><Chart option={flow} title="12-month cash flow" motion={motion} select={(name,series)=>{const m=dash.history.find(x=>monthName(x.month)===name);if(m)drill({month:m.month,kind:series==='Income'?'income':series==='Spending'?'expense':''})}}/>
 <details><summary>View cash flow as a table</summary><table><thead><tr><th>Month</th><th>Income</th><th>Spending</th><th>Closing</th></tr></thead><tbody>{dash.history.map(h=><tr key={h.month}><td><button className="link" onClick={()=>drill({month:h.month})}>{monthName(h.month)}</button></td><td>{cash(h.income)}</td><td>{cash(h.spending)}</td><td>{cash(h.closing)}</td></tr>)}</tbody></table></details></section>
 <section className="panel"><h2>Spending by category</h2><p>Select a category to see its transactions.</p>{dash.categories.length?<Chart option={expenses} title="Category spending" motion={motion} select={name=>drill({category:name,kind:'expense'})}/>:<div className="empty">No expenses in this period.</div>}<div className="chips">{dash.categories.map(([name])=><button key={name} onClick={()=>drill({category:name,kind:'expense'})}>{name}</button>)}</div></section></div>
 <div className="three"><section className="panel"><h2>Month over month</h2><p>Compared with {monthName(dash.previous.month)}</p>{([['Income',dash.current.income-dash.previous.income],['Spending',dash.current.spending-dash.previous.spending],['Closing balance',dash.current.closing-dash.previous.closing]] as [string,number][]).map(([k,v])=><div className="datum" key={k}><span>{k}</span><strong>{v>0?'+':''}{cash(v)}</strong></div>)}</section>
 {([['Top merchants',dash.merchants,'merchant'],['Payment methods',dash.payments,'payment']] as const).map(([title,list,key])=><section className="panel" key={title}><h2>{title}</h2>{list.length?list.slice(0,5).map(([name,n])=><button className="datum link" key={name} onClick={()=>drill({[key]:name,kind:'expense'})}><span>{name}</span><strong>{cash(n)}</strong></button>):<p>No expenses in this period.</p>}</section>)}</div>
 </>}
 {page==='Transactions'&&<section className="panel"><div className="toolbar"><label>Search<input value={filters.search} onChange={e=>filter({search:e.target.value})} type="search" placeholder="Merchant, note, or category"/></label><label>Month<input type="month" value={filters.month} onChange={e=>filter({month:e.target.value})}/></label><Select label="Currency" value={filters.currency} set={v=>filter({currency:v})} values={boot.currencies} all="All"/><Select label="Category" value={filters.category} set={v=>filter({category:v})} values={boot.categories} all="All"/><Select label="Type" value={filters.kind} set={v=>filter({kind:v})} values={['expense','income']} all="All"/><Select label="Sort" value={sort} set={v=>{T(v);O(0)}} values={['newest','oldest','amount']}/></div>
 <div className="between"><span>{filtered.length} transactions{filters.ids?' · Ask matches':''}{filters.payment?' · '+filters.payment:''}{filters.merchant?' · '+filters.merchant:''}</span><div><button onClick={()=>{F(empty);O(0)}}>Clear filters</button> <button className="primary" onClick={()=>edit(blank())}>Manual entry</button></div></div>
 <div className="table-wrap"><table><thead><tr><th>Date</th><th>Merchant or source</th><th>Type</th><th>Category</th><th>Payment</th><th>Amount</th><th>Actions</th></tr></thead><tbody>{filtered.slice(offset,offset+25).map(e=><tr key={e.id}><td>{e.day}</td><td title={e.note}>{e.name}</td><td><span className={'badge '+e.kind}>{e.kind}</span></td><td>{e.category||'—'}</td><td>{e.payment||'—'}</td><td>{money(e.cents,e.currency)}</td><td><button className="link" onClick={()=>edit(e)}>Edit</button><button className="link danger" onClick={()=>{if(window.confirm('Delete this transaction?'))void work('Deleting transaction',async()=>{S(await api<Status>('delete',{id:e.id}));O(0);await refresh()})}}>Delete</button></td></tr>)}</tbody></table></div>
 {!filtered.length&&<p className="empty">No transactions match these filters.</p>}<div className="actions"><button disabled={!offset} onClick={()=>O(offset-25)}>Previous</button><button disabled={offset+25>=filtered.length} onClick={()=>O(offset+25)}>Next</button></div></section>}
 {page==='Log'&&<><section className="panel compose"><h2>Transaction note</h2><p>Example: salary 75000 today + cab 490 UPI yesterday</p><textarea aria-label="Transaction note" maxLength={3000} value={note} onChange={e=>N(e.target.value)} onKeyDown={e=>{if(e.ctrlKey&&e.key==='Enter'&&note.trim())void parse()}}/><div className="actions start"><button className="primary" disabled={!note.trim()||!!busy} onClick={parse}>Log note</button><button onClick={()=>edit(blank())}>Manual entry</button><button disabled={!status?.undo||!!busy} onClick={()=>{if(window.confirm('Reverse the last saved batch?'))void work('Undoing last batch',async()=>{S(await api<Status>('undo'));await refresh();H('Last batch undone.')})}}>Undo last save</button></div><label className="toggle"><input type="checkbox" checked={auto} onChange={e=>{Auto(e.target.checked);localStorage.setItem('auto',e.target.checked?'on':'off')}}/>Automatically save verified notes</label></section>
 {!!draft.length&&<section className="panel"><h2>Review entries</h2>{warning&&<p className="warning">{warning}</p>}{draft.map((e,i)=><div className="datum" key={i}><span>{e.day} · {e.name} · {e.category||e.kind}</span><strong>{money(e.cents,e.currency)}</strong><button onClick={()=>Edit({entry:e,save:value=>{Dr(old=>old.map((r,j)=>i===j?value:r));Edit(null)}})}>Edit</button><button onClick={()=>Dr(old=>old.filter((_,j)=>i!==j))}>Remove</button></div>)}<div className="actions"><button onClick={()=>Dr([])}>Cancel review</button><button className="primary" disabled={!!busy} onClick={()=>work('Saving reviewed entries',()=>saveDraft(draft))}>Save reviewed entries</button></div></section>}
 <section className="panel"><h2>Recent transactions</h2>{rows.slice(0,5).map(e=><div className="datum" key={e.id}><span>{e.day} · {e.name} · {e.category||e.kind}</span><strong>{money(e.cents,e.currency)}</strong></div>)}</section></>}
 {page==='Ask'&&<><section className="panel compose"><label>Your question<textarea placeholder="How much did I spend on food this month?" value={question} onChange={e=>Q(e.target.value)} onKeyDown={e=>{if(e.ctrlKey&&e.key==='Enter'&&question.trim())void ask()}}/></label><div className="actions start"><button className="primary" disabled={!question.trim()||!!busy} onClick={ask}>Ask</button><button disabled={!!busy} onClick={()=>work('Clearing conversation',async()=>{await api('clear_ask');A([])})}>Clear conversation</button></div></section>
 {[...answers].reverse().map(({question:q,value},i)=><section className="panel answer" key={answers.length-i}><h2>{q}</h2><pre>{value.answer}</pre>{value.filters&&<><div className="chips">{['action','currency','category','kind','start','end','payment','name'].filter(k=>value.filters?.[k]).map(k=><span className="badge" key={k}>{k}: {String(value.filters?.[k])}</span>)}</div><button onClick={()=>drill({month:'',currency:'',ids:value.ids})}>View matching transactions</button></>}</section>)}</>}
 {page==='Budgets'&&dash&&<section className="panel"><h2>Monthly category limits</h2><p>Limits repeat each month. Unused amounts expire at month end.</p><div className="three budgets">{dash.budgets.map(b=><article className="budget" key={b.category}><h3>{b.category}</h3><strong>{cash(b.spent)}</strong><span>{b.limit===null?'No limit set':' of '+cash(b.limit)}</span>{b.limit!==null&&<><progress max={b.limit} value={Math.min(b.limit,b.spent)} aria-label={b.category+' budget use'}/><p className={(b.remaining??0)<0?'danger':''}>{cash(Math.abs(b.remaining??0))} {(b.remaining??0)<0?'over budget':'remaining'}</p></>}<button onClick={()=>Limit({category:b.category,amount:b.limit===null?'':(b.limit/100).toFixed(2)})}>Set limit</button></article>)}</div></section>}

 {page==='Monthly review'&&(review&&review.month===month&&review.currency===currency
  ?<MonthlyReview data={review} cash={cash} busy={!!busy}
    drill={ids=>drill({month:'',ids})}
    refresh={()=>void work('Refreshing monthly review',async()=>{Review(await api<ReviewData>('review',{month,currency}))})}
    save={(manual,mark)=>void work(mark?'Marking month reviewed':'Saving checklist',async()=>{
      const result=await api<ReviewData>('review_save',{month,currency,fingerprint:review.fingerprint,...manual,mark_reviewed:!!mark})
      Review(result);if(mark)H('Month marked as reviewed.')
    })}/>
  :<section className="panel"><p>{error?'The review is unavailable. Switch months or reopen the screen to retry.':'Loading monthly review…'}</p></section>)}
 {page==='Passbook'&&<><section className="panel"><h2>Review a bank statement</h2><p>The PDF stays on this computer. Only explicitly approved rows are saved.</p><div className="actions start"><button className="primary" disabled={!!busy} onClick={()=>work('Reading PDF locally',async()=>{Pass(await api<PassRow[]>('passbook_open'));Ap([]);Sel(null)})}>Choose PDF</button>{!!pass.length&&<><button disabled={!!busy} onClick={()=>work('Refreshing ledger matches',async()=>{Pass(await api<PassRow[]>('passbook_refresh'));Ap([])})}>Refresh matches</button><button disabled={!!busy} onClick={()=>work('Closing review',async()=>{await api('passbook_close');Pass([]);Ap([]);Sel(null)})}>Cancel review</button><button className="primary" disabled={!approved.length||!!busy} onClick={savePass}>Import approved ({approved.length})</button></>}</div></section>
 {!!pass.length&&<section className="panel">{pass.some(r=>r.skipped)&&<p className="warning">Skipped pages: {pass.filter(r=>r.skipped).map(r=>r.page).join(', ')}. Check them separately.</p>}<div className="table-wrap passbook"><table><thead><tr><th>Approve</th><th>Page</th><th>Date</th><th>Type</th><th>Amount</th><th>Match</th><th>Review</th></tr></thead><tbody>{pass.map((r,i)=><tr key={i} className={selection===i?'selected':''}><td><input type="checkbox" aria-label={'Approve row '+(i+1)} checked={approved.includes(i)} disabled={r.skipped||!r.entry||r.pair!==null||!!busy} onChange={e=>Ap(old=>e.target.checked?[...old,i]:old.filter(x=>x!==i))}/></td><td>{r.page}</td><td>{r.day||'—'}</td><td>{r.entry?.kind||'—'}</td><td>{r.entry?money(r.entry.cents,r.entry.currency):'—'}</td><td>{r.pair!==null?'Already logged':r.status}</td><td><button className="link" onClick={()=>Sel(i)}>Details</button>{!r.skipped&&<button className="link" onClick={()=>Edit({entry:r.entry||{...blank(),day:r.day||today()},private:true,save:entry=>void work('Updating passbook review',async()=>{Pass(await api<PassRow[]>('passbook_edit',{index:i,entry}));Ap([]);Edit(null)})})}>Edit</button>}</td></tr>)}</tbody></table></div>
 {selection!==null&&pass[selection]&&<div className="match"><h3>Page {pass[selection].page} · {pass[selection].status}</h3>{pass[selection].issues.map(issue=><p key={issue}>{issue}</p>)}{pass[selection].candidates.map(e=><div key={e.id} className="datum"><span>#{e.id} · {e.day} · {e.name} · {money(e.cents,e.currency)}</span><button disabled={!!busy} onClick={()=>work('Updating match',async()=>{Pass(await api<PassRow[]>('passbook_pair',{index:selection,id:pass[selection].pair===e.id?null:e.id}));Ap(old=>old.filter(i=>i!==selection))})}>{pass[selection].pair===e.id?'Clear match':'Mark already logged'}</button></div>)}</div>}</section>}</>}
 {page==='Settings'&&<section className="panel"><h2>Local setup</h2><div className="datum"><span>Ollama model</span><strong>{boot.model}</strong></div><div className="datum"><span>Excel report</span><strong>{boot.report}</strong></div><label className="toggle"><input type="checkbox" checked={!motion} onChange={e=>V(!e.target.checked)}/>Reduce motion</label><div className="actions start"><button disabled={!!busy} onClick={()=>work('Checking Ollama',async()=>{const r=await api<{installed:boolean}>('check_model');H(r.installed?'Ollama is ready.':'Install the configured model in Ollama.')})}>Check Ollama</button><button disabled={!!busy} onClick={()=>work('Importing workbook',async()=>{const r=await api<(Status&{count:number})|null>('import_workbook');if(r){await refresh();H(r.count+' rows imported.')}})}>Import existing workbook</button><button disabled={!!busy} onClick={()=>work('Updating Excel',async()=>S(await api<Status>('retry')))}>Retry Excel update</button><button onClick={()=>P('Passbook')}>Reconcile passbook</button></div></section>}
 </main><footer>{busy&&<i aria-hidden/>}<span role="status">{busy||message||'Local workspace'}</span><span>{status?.excel}</span></footer>
 {editor&&<EntryForm key={editor.entry.id??editor.entry.name} editor={editor} boot={boot} close={()=>Edit(null)} busy={busy}/>}
 {budget&&<div className="shade"><form className="dialog compact" role="dialog" aria-modal="true" aria-label="Budget limit" onSubmit={e=>{e.preventDefault();void work('Saving budget',async()=>{await api('budget_save',{month,currency,...budget});Limit(null);await refresh();H('Budget saved.')})}}><h2>{budget.category} budget</h2><p>Effective from {monthName(month)}. Enter 0 to turn off this limit.</p><label>Monthly limit ({currency})<input autoFocus required inputMode="decimal" pattern={'[0-9]+(\\.[0-9]{1,2})?'} value={budget.amount} onChange={e=>Limit({...budget,amount:e.target.value})}/></label><div className="actions"><button type="button" onClick={()=>Limit(null)}>Cancel</button><button className="primary" disabled={!!busy}>Save limit</button></div></form></div>}
 </div>
}
createRoot(document.getElementById('root')!).render(<App/>)
