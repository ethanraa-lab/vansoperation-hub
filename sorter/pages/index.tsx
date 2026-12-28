import Head from 'next/head';
import {useMemo,useState} from 'react';
import * as XLSX from 'xlsx';
import {plan,type Row} from '../engine';
declare global {interface Window {HubExports:{workbook:(x:typeof XLSX,w:XLSX.WorkBook,file:string,activity:string,details:{market:string,items:number})=>void}; Runs:{add:(s:string,d:{market:string,items?:number})=>void}}}
async function read(file:File, sheet:string){
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array',raw:true});
  const name=wb.SheetNames.find(n=>n.toLowerCase()===sheet.toLowerCase()) || (wb.SheetNames.length===1?wb.SheetNames[0]:'');
  if(!name)throw Error('Missing '+sheet+' worksheet.');
  const matrix=XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name],{header:1,raw:true,blankrows:false});
  const headers=(matrix.shift()||[]).map(k=>String(k).trim().replace(/^Variant Compare[- ]At Price$/i,'Variant Compare At Price'));
  const required=sheet==='Products'?[['ID','Handle'],['Variant Price'],['Variant Compare At Price']]:[['ID'],['Handle'],['Sort: Product ID','Sort: Product Handle']];
  for(const options of required)if(!options.some(k=>headers.includes(k)))throw Error(sheet+' needs '+options.join(' or ')+'.');
  if(!matrix.length)throw Error(sheet+' has no data rows.');
  return matrix.map(cells=>Object.fromEntries(headers.map((k,i)=>[k,String(cells[i]??'').trim()])) as Row);
}
export default function Page(){const [batch,setBatch]=useState(0);return <Batch key={batch} reset={()=>setBatch(n=>n+1)}/>}
function Batch({reset}:{reset:()=>void}){
  const [market,setMarket]=useState('MY'),[products,setProducts]=useState<Row[]>([]),[links,setLinks]=useState<Row[]>([]);
  const [selected,select]=useState<string[]>([]),[error,setError]=useState(''),[busy,setBusy]=useState(false),[ack,setAck]=useState(false);
  const result=useMemo(()=>{try{return {groups:plan(products,links,market),error:''}}catch(e){return {groups:[],error:String(e)}}},[products,links,market]);
  const chosen=result.groups.filter(c=>selected.includes(c.id));
  const blocked=!products.length || !chosen.length || chosen.some(c=>c.errors.length);
  const warnings=chosen.some(c=>c.warnings.length || c.rows.some(r=>r.issue));
  async function upload(file:File|undefined,sheet:string){
    const save=sheet==='Products'?setProducts:setLinks;
    save([]);select([]);setAck(false);setError('');if(!file)return;
    setBusy(true);
    try{const rows=await read(file,sheet);save(rows);window.Runs.add('Loaded '+sheet+' for sorting',{market,items:rows.length})}
    catch(e){setError(String(e))}finally{setBusy(false)}
  }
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
  {['Products','Collections'].map(s=><label key={s}>{s} export<input disabled={busy} type="file" accept=".xlsx,.xls,.csv" onChange={e=>upload(e.target.files?.[0],s)}/></label>)}</div>
  <p role="status">{busy?'Reading workbook…':error||result.error}</p></section>
  {!!result.groups.length && <section><h2>Select collections</h2>{result.groups.map(c=><label className="choice" key={c.id}><input type="checkbox" checked={selected.includes(c.id)} onChange={e=>{select(e.target.checked?[...selected,c.id]:selected.filter(id=>id!==c.id));setAck(false)}}/>{c.handle} · {c.id} · {c.rows.length} links</label>)}</section>}
  {chosen.map(c=><section key={c.id}><h2>{c.handle}</h2>{[...new Set([...c.errors,...c.warnings])].map(s=><p className="issue" key={s}>{s}</p>)}<p>{Object.entries(c.rows.reduce<Record<string,number>>((counts,r)=>{counts[r.label]=(counts[r.label]||0)+1;return counts},{})).map(([k,v])=>k+' '+v).join(' · ')}</p>
  <div className="grid" tabIndex={0}><table><thead><tr>{['Old position','New position','Product','Group','Validation'].map(k=><th key={k}>{k}</th>)}</tr></thead><tbody>{c.rows.map((r,i)=><tr key={i}><td>{r.old||'—'}</td><td>{i+1}</td><td>{r.handle||r.id}</td><td>{r.label}</td><td>{r.issue||'—'}</td></tr>)}</tbody></table></div></section>)}
  {!!chosen.length && <section>{warnings&&<label className="choice"><input type="checkbox" checked={ack} onChange={e=>setAck(e.target.checked)}/>I reviewed the flagged types and collection warnings.</label>}<button className="primary" disabled={blocked||busy||(warnings&&!ack)} onClick={download}>Download Collections workbook</button></section>}
  </main>
}
