import UploadCard from '../UploadCard';
import Head from 'next/head';
import {useMemo,useState} from 'react';
import * as XLSX from 'xlsx';
import {plan,type Row} from '../engine';
declare global {interface Window {HubExports:{workbook:(x:typeof XLSX,w:XLSX.WorkBook,file:string,activity:string,details:{market:string,items:number})=>void}; Runs:{add:(s:string,d:{market:string,items?:number})=>void}}}
export default function Page(){const [batch,setBatch]=useState(0);return <Batch key={batch} reset={()=>setBatch(n=>n+1)}/>}
function Batch({reset}:{reset:()=>void}){
  const [market,setMarket]=useState('MY'),[products,setProducts]=useState<Row[]>([]),[links,setLinks]=useState<Row[]>([]);
  const [selected,select]=useState<string[]>([]),[busy,setBusy]=useState(false),[ack,setAck]=useState(false);
  const result=useMemo(()=>{try{return {groups:plan(products,links,market),error:''}}catch(e){return {groups:[],error:String(e)}}},[products,links,market]);
  const chosen=result.groups.filter(c=>selected.includes(c.id));
  const blocked=!products.length || !chosen.length || chosen.some(c=>c.errors.length);
  const warnings=chosen.some(c=>c.warnings.length || c.rows.some(r=>r.issue));
  function download(){
    if(blocked || (warnings && !ack))return;
    const rows=chosen.flatMap(c=>c.rows.map((r,i)=>({ID:c.id,Handle:c.handle,Command:'UPDATE','Sort Order':'Manual','Sort: Product ID':r.id,'Sort: Product Handle':r.handle,'Sort: Position':i+1})));
    const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),'Collections');
    window.HubExports.workbook(XLSX,wb,'Vans-'+market+'-Collections-'+new Date().toISOString().slice(0,10)+'.xlsx','Exported collection sort order',{market,items:rows.length});
  }
  return <main className="sorter"><Head><title>Shopify Collection Auto-Sorter · Dotcom Tools Hub</title></Head>
  <header><div><small>VANS · SHOPIFY</small><h1>Shopify Collection Auto-Sorter</h1><p>Prepare collection positions for a manual Matrixify import.</p></div><button disabled={busy} onClick={()=>{window.Runs.add('Started new sorting batch',{market});reset()}}>New batch</button></header>
  <section><h2>Choose your exports</h2><p>Use files from the same store. Include variant prices in Products and linked products in Collections. A product goes into Sale when any variant has a compare-at price above its price.</p>
  <div className="inputs"><label>Store<select disabled={busy||!!products.length||!!links.length} value={market} onChange={e=>setMarket(e.target.value)}><option>MY</option><option>SG</option></select></label>
</div><div className="uploads">{['Products','Collections'].map(kind=><UploadCard key={kind} kind={kind} busy={busy} lock={setBusy} change={rows=>{
    (kind==='Products'?setProducts:setLinks)(rows);select([]);setAck(false);
    if(rows.length)window.Runs.add('Loaded '+kind+' for sorting',{market,items:rows.length});
  }}/>)}</div>
  <p role="status">{busy?'Reading workbook…':result.error}</p></section>
  {!!result.groups.length && <section><h2>Select collections</h2>{result.groups.map(c=><label className="choice" key={c.id}><input type="checkbox" checked={selected.includes(c.id)} onChange={e=>{select(e.target.checked?[...selected,c.id]:selected.filter(id=>id!==c.id));setAck(false)}}/>{c.handle} · {c.id} · {c.rows.length} links</label>)}</section>}
  {chosen.map(c=><section key={c.id}><h2>{c.handle}</h2>{[...new Set([...c.errors,...c.warnings])].map(s=><p className="issue" key={s}>{s}</p>)}<p>{Object.entries(c.rows.reduce<Record<string,number>>((counts,r)=>{counts[r.label]=(counts[r.label]||0)+1;return counts},{})).map(([k,v])=>k+' '+v).join(' · ')}</p>
  <div className="grid" tabIndex={0}><table><thead><tr>{['Old position','New position','Product','Group','Validation'].map(k=><th key={k}>{k}</th>)}</tr></thead><tbody>{c.rows.map((r,i)=><tr key={i}><td>{r.old||'—'}</td><td>{i+1}</td><td>{r.handle||r.id}</td><td>{r.label}</td><td>{r.issue||'—'}</td></tr>)}</tbody></table></div></section>)}
  {!!chosen.length && <section>{warnings&&<label className="choice"><input type="checkbox" checked={ack} onChange={e=>setAck(e.target.checked)}/>I reviewed the flagged types and collection warnings.</label>}<button className="primary" disabled={blocked||busy||(warnings&&!ack)} onClick={download}>Download Collections workbook</button></section>}
  </main>
}
