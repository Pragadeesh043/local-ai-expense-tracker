import type { ReactNode } from 'react'

type Driver = {label:string; current:number; previous:number; change:number; ids:number[]}
type Manual = {ledger_complete:boolean; passbook_checked:boolean}
export type ReviewData = {
  month:string;currency:string;fingerprint:string;status:string;reviewed_at:string|null;manual:Manual
  current:{opening:number;income:number;spending:number;closing:number;savings:number|null}
  previous:{month:string};previous_spending:number|null;previous_pct:number|null;average:number|null;average_months:number
  comparison_ids:number[];drivers:{category:Driver[];merchant:Driver[]}
  largest:{id:number;day:string;name:string;cents:number}[];others:number[]
  duplicates:{label:string;day:string;cents:number;ids:number[]}[]
  overruns:{category:string;remaining:number;ids:number[]}[]
}

const dateLabel=(value:string)=>new Intl.DateTimeFormat('en',{month:'long',year:'numeric'}).format(new Date(value+'-01T12:00:00'))
function Items({children,empty}:{children:ReactNode[];empty:string}){
  return children.length?<ul className="review-items">{children}</ul>:<p className="review-empty">{empty}</p>
}

export function MonthlyReview({data,cash,busy,drill,save,refresh}:{
  data:ReviewData;cash:(amount:number)=>string;busy:boolean;drill:(ids:number[])=>void
  save:(next:Manual,mark?:boolean)=>void;refresh:()=>void
}){
  const difference=data.previous_spending===null?null:data.current.spending-data.previous_spending
  const signed=(amount:number)=>(amount>0?'+':'')+cash(amount)
  const numbers=[data.current.spending,data.previous_spending??0,data.average??0]
  const maximum=Math.max(...numbers,1)
  const measures=[
    {label:dateLabel(data.month),amount:data.current.spending},
    {label:'Previous month',amount:data.previous_spending},
    {label:'Recent average',amount:data.average},
  ]
  const metrics:[string,number][]=[['Opening balance',data.current.opening],['Income',data.current.income],
    ['Spending',data.current.spending],['Closing balance',data.current.closing]]
  const hasManualChecks=data.manual.ledger_complete&&data.manual.passbook_checked
  return <div data-review-ready>
    <div className="metrics">{metrics.map(([label,value])=><section className={'metric '+(label==='Closing balance'?'focus':'')} key={label}><span>{label}</span><strong>{cash(value)}</strong></section>)}
      <section className="metric"><span>Savings rate</span><strong>{data.current.savings===null?'—':(data.current.savings*100).toFixed(1)+'%'}</strong></section></div>
    <div className="review-grid">
      <section className="panel review-comparison">
        <h2>How spending changed</h2>
        <p>{difference===null?'No earlier ledger history for this currency.':
          difference===0?'Spending was unchanged from the previous month.':
          signed(difference)+' vs. '+dateLabel(data.previous.month)+(data.previous_pct===null?'':' ('+(data.previous_pct>0?'+':'')+data.previous_pct+'%)')}</p>
        {measures.map(({label,amount})=><div className="review-bar" key={label}><span>{label}</span><strong>{amount===null?'—':cash(amount)}</strong><div className="review-track" aria-hidden="true"><div style={{width:(100*(amount??0)/maximum)+'%'}}/></div></div>)}
        {data.average_months>0&&<p>Average across {data.average_months} prior {data.average_months===1?'month':'months'}.</p>}
        {!!data.comparison_ids.length&&<button className="link" onClick={()=>drill(data.comparison_ids)}>View comparison transactions</button>}
      </section>
      <section className="panel" id="month-checklist">
        <div className="review-heading"><h2>Month-end checklist</h2><span className={'badge '+(data.status==='Reviewed'?'income':'')}>{data.status}</span></div>
        {data.status==='Review needs updating'&&<p className="warning">Entries, budget limits, or a confirmation changed. Check the month again before marking it reviewed.</p>}
        <div className="review-checks">
          <button className="datum link" disabled={!data.others.length} onClick={()=>drill(data.others)}><span>Expenses in OTHERS</span><strong>{data.others.length}</strong></button>
          <button className="datum link" disabled={!data.duplicates.length} onClick={()=>drill(data.duplicates.flatMap(group=>group.ids))}><span>Possible duplicate groups</span><strong>{data.duplicates.length}</strong></button>
          <button className="datum link" disabled={!data.overruns.length} onClick={()=>drill(data.overruns.flatMap(category=>category.ids))}><span>Categories over budget</span><strong>{data.overruns.length}</strong></button>
        </div>
        {!!data.duplicates.length&&<details><summary>Inspect possible duplicate groups</summary><p>Repeat payments can be legitimate. Review each match before changing the ledger.</p>
          <Items empty="">{data.duplicates.map(group=><li key={group.ids.join(',')}><button className="datum link" onClick={()=>drill(group.ids)}><span>{group.day} · {group.label}</span><strong>{group.ids.length} × {cash(group.cents)}</strong></button></li>)}</Items></details>}
        {!!data.overruns.length&&<details><summary>Inspect budget overruns</summary>
          <Items empty="">{data.overruns.map(item=><li key={item.category}><button className="datum link" onClick={()=>drill(item.ids)}><span>{item.category}</span><strong>{cash(-item.remaining)} over</strong></button></li>)}</Items></details>}
        <label className="toggle"><input type="checkbox" checked={data.manual.ledger_complete} disabled={busy} onChange={e=>save({...data.manual,ledger_complete:e.target.checked})}/>Income and expenses are complete</label>
        <label className="toggle"><input type="checkbox" checked={data.manual.passbook_checked} disabled={busy} onChange={e=>save({...data.manual,passbook_checked:e.target.checked})}/>Bank or passbook check is complete</label>
        <div className="actions"><button disabled={busy} onClick={refresh}>Refresh checks</button><button className="primary" disabled={busy||!hasManualChecks||data.status==='Reviewed'} onClick={()=>save(data.manual,true)}>Mark reviewed</button></div>
        {data.reviewed_at&&<p className="review-date">Last reviewed {new Date(data.reviewed_at).toLocaleString()}.</p>}
      </section>
    </div>
    <div className="three">
      {([['Category changes',data.drivers.category],['Merchant changes',data.drivers.merchant]] as const).map(([title,drivers])=><section className="panel" key={title}>
        <h2>{title}</h2><p>Largest increases and decreases vs. the previous month.</p>
        <Items empty={data.previous_spending===null?'No comparable month yet.':'No spending changes in this group.'}>{[
          ...drivers.filter(row=>row.change>0).slice(0,3),...drivers.filter(row=>row.change<0).slice(0,3)
        ].map(row=><li key={row.label}><button className="datum link" onClick={()=>drill(row.ids)}><span>{row.label}</span><strong>{signed(row.change)}</strong></button></li>)}</Items>
      </section>)}
      <section className="panel"><h2>Largest expenses</h2><p>Individual transactions for {dateLabel(data.month)}.</p><Items empty="No expenses this month.">{data.largest.map(row=><li key={row.id}><button className="datum link" onClick={()=>drill([row.id])}><span>{row.name}<small>{row.day}</small></span><strong>{cash(row.cents)}</strong></button></li>)}</Items></section>
    </div>
  </div>
}
