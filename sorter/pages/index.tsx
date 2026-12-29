import CategoryEditor from '../CategoryEditor';
import {arrange,defaultOrder} from '../category-order';
import UploadCard from '../UploadCard';
import Head from 'next/head';
import {loadDraft,saveDraft,type Draft} from '../draft';
import {useEffect,useMemo,useState} from 'react';
import * as XLSX from 'xlsx';
import {plan,type Row} from '../engine';
declare global {interface Window {HubExports:{workbook:(x:typeof XLSX,w:XLSX.WorkBook,file:string,activity:string,details:{market:string,items:number})=>void}; Runs:{add:(s:string,d:{market:string,items?:number})=>void}}}
export default function Page(){
  const [saved,setSaved]=useState<Draft>(),[loaded,setLoaded]=useState(false),[batch,setBatch]=useState(0),[notice,warn]=useState('');
  useEffect(()=>{loadDraft().then(setSaved).catch(()=>warn('Browser storage is unavailable. This batch may be lost on reload.')).finally(()=>setLoaded(true))},[]);
  async function reset(){
    try{await saveDraft();setSaved(undefined);setBatch(n=>n+1)}
    catch{warn('Could not clear the saved batch in this browser.')}
  }
  if(!loaded)return <main className="sorter">Opening your batch…</main>;
  return <>{notice&&<p role="alert">{notice}</p>}<Batch key={batch} saved={saved} reset={reset} warn={warn}/></>
}
function Batch({saved,reset,warn}:{saved?:Draft;reset:()=>Promise<void>;warn:(message:string)=>void}){
  const [market,setMarket]=useState(saved?.market??'MY'),[products,setProducts]=useState<Row[]>(saved?.products??[]),[links,setLinks]=useState<Row[]>(saved?.links??[]);
  const [selected,select]=useState<string[]>(saved?.selected??[]),[busy,setBusy]=useState(false),[ack,setAck]=useState(saved?.ack??false);
  const [uploads,setUploads]=useState<Draft['uploads']>(saved?.uploads??{});
  const [orders,setOrders]=useState<NonNullable<Draft['orders']>>(saved?.orders??{});
  const result=useMemo(()=>{try{return {groups:plan(products,links,market),error:''}}catch(e){return {groups:[],error:String(e)}}},[products,links,market]);
  const [review,setReview]=useState(saved?.review??false);
  useEffect(()=>{
    if(!Object.keys(uploads).length && market==='MY'){saveDraft().catch(()=>warn('Browser storage is unavailable.'));return}
    saveDraft({market,products,links,selected,ack,review,uploads,orders}).catch(()=>warn('This batch could not be saved. Check browser storage before reloading.'));
  },[market,products,links,selected,ack,review,uploads,orders,warn]);
  const ready=products.length>0 && links.length>0 && !result.error && result.groups.length>0;
  function showCollections(){
    setReview(true);
    requestAnimationFrame(()=>document.getElementById('choose-collections')?.focus());
  }
  const chosen=result.groups.filter(c=>selected.includes(c.id)).map(c=>({...c,rows:arrange(c.rows,orders[c.id]??defaultOrder)}));
  const blocked=!products.length || !chosen.length || chosen.some(c=>c.errors.length);
  const warnings=chosen.some(c=>c.warnings.length || c.rows.some(r=>r.issue));
  function download(){
    if(blocked || (warnings && !ack))return;
    const rows=chosen.flatMap(c=>c.rows.map((r,i)=>({ID:c.id,Handle:c.handle,Command:'UPDATE','Sort Order':'Manual','Sort: Product ID':r.id,'Sort: Product Handle':r.handle,'Sort: Position':i+1})));
    const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),'Collections');
    window.HubExports.workbook(XLSX,wb,'Vans-'+market+'-Collections-'+new Date().toISOString().slice(0,10)+'.xlsx','Exported collection sort order',{market,items:rows.length});
  }
  return <main className="sorter"><Head><title>Shopify Collection Auto-Sorter · Dotcom Tools Hub</title></Head>
  <header><div><small>VANS · SHOPIFY</small><h1>Shopify Collection Auto-Sorter</h1><p>Prepare collection positions for a manual Matrixify import.</p></div><button disabled={busy} onClick={async()=>{setBusy(true);await reset();setBusy(false);window.Runs.add('Started new sorting batch',{market})}}>New batch</button></header>
  <section><h2>1. Upload your store exports</h2><p>Use files from the same store. Include variant prices in Products and linked products in Collections. A product goes into Sale when any variant has a compare-at price above its price.</p>
  <fieldset className="store-picker" disabled={busy}>
    <legend>Store</legend>
    <div>{['MY','SG'].map(store=><label key={store}>
      <input type="radio" name="sorter-store" value={store} checked={market===store} onChange={()=>{setMarket(store);setAck(false)}}/>
      <span>{store}</span>
    </label>)}</div>
  </fieldset>
  <div className="uploads">{['Products','Collections'].map(kind=><UploadCard key={kind} kind={kind} value={uploads[kind]} update={value=>setUploads(previous=>({...previous,[kind]:value}))} busy={busy} lock={setBusy} change={rows=>{
    (kind==='Products'?setProducts:setLinks)(rows);select([]);setOrders({});setAck(false);setReview(false);
    if(rows.length)window.Runs.add('Loaded '+kind+' for sorting',{market,items:rows.length});
  }}/>)}</div>
  <div className="sorter-next"><p role="status">{busy?'Reading workbook…':result.error||(!products.length&&!links.length?'Choose a Products file and a Collections file to continue.':!products.length?'Choose a valid Products worksheet to continue.':!links.length?'Choose a valid Collections worksheet to continue.':'Both files passed the worksheet checks. Continue to select your collections.')}</p><button className="primary" disabled={busy||!ready} onClick={showCollections}>Continue to collections →</button></div></section>
  {review && <section><h2 id="choose-collections" tabIndex={-1}>2. Select collections</h2><p>Select the collections you want to arrange. Review flagged rows before downloading.</p><div className="collection-picker" role="group" aria-labelledby="choose-collections">
    {result.groups.map(c=><label className="collection-option" key={c.id}>
      <input type="checkbox" checked={selected.includes(c.id)} onChange={e=>{select(e.target.checked?[...selected,c.id]:selected.filter(id=>id!==c.id));setAck(false)}}/>
      <span><strong>{c.handle}</strong><small>ID {c.id} · {c.rows.length} {c.rows.length===1?'link':'links'}</small></span>
    </label>)}
  </div></section>}
  {chosen.map(c=><section key={c.id}><h2>{c.handle}</h2>{[...new Set([...c.errors,...c.warnings])].map(s=><p className="issue" key={s}>{s}</p>)}<CategoryEditor rows={c.rows} order={orders[c.id]??defaultOrder} change={order=>{setOrders(prev=>({...prev,[c.id]:order}));setAck(false)}}/>
  <details className="position-preview"><summary>Preview {c.rows.length} product positions</summary><div className="grid" tabIndex={0}><table><thead><tr>{['Old position','New position','Product','Group','Validation'].map(k=><th key={k}>{k}</th>)}</tr></thead><tbody>{c.rows.map((r,i)=><tr key={i}><td>{r.old||'—'}</td><td>{i+1}</td><td>{r.handle||r.id}</td><td>{r.label}</td><td>{r.issue||'—'}</td></tr>)}</tbody></table></div></details></section>)}
  {!!chosen.length && <section><h2>Export to Vans {market}</h2>{chosen.some(c=>c.errors.length>0)&&<div className="export-errors" role="status"><strong>Resolve these issues to download</strong>{chosen.filter(c=>c.errors.length>0).map(c=><details key={c.id} open><summary>{c.handle}</summary><ul>{[...new Set(c.errors)].map(error=><li key={error}>{error}</li>)}</ul></details>)}{market!=='SG' && chosen.some(c=>c.id==='519563149443')&&<button onClick={()=>{setMarket('SG');setAck(false)}}>Use Vans SG for this batch</button>}</div>}{warnings&&<label className="choice"><input type="checkbox" checked={ack} onChange={e=>setAck(e.target.checked)}/>I reviewed the flagged types and collection warnings.</label>}<button className="download-workbook" disabled={blocked||busy||(warnings&&!ack)} onClick={download}><svg aria-hidden="true" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M12 3v12m-5-5 5 5 5-5M4 16v4h16v-4"/></svg>Download Collections workbook</button></section>}
  </main>
}
