import {useRef,useState} from 'react';
import * as XLSX from 'xlsx';
import type {Row} from './engine';

type Props={kind:string; busy:boolean; lock:(value:boolean)=>void; change:(rows:Row[])=>void};
export default function UploadCard({kind,busy,lock,change}:Props){
  const picker=useRef<HTMLInputElement>(null), dialog=useRef<HTMLDialogElement>(null);
  const [file,setFile]=useState(''),[book,setBook]=useState<XLSX.WorkBook>(),[sheet,setSheet]=useState('');
  const [sample,setSample]=useState<string[][]>([]),[count,setCount]=useState(0),[error,setError]=useState('');
  function selectSheet(wb:XLSX.WorkBook,name:string){
    setSheet(name);setError('');setSample([]);setCount(0);change([]);
    if(!name)return;
    const matrix=XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name],{header:1,raw:true,blankrows:false});
    const [first=[],...data]=matrix;
    setSample(matrix.slice(0,21).map(row=>Array.from(row,v=>String(v??''))));setCount(data.length);
    const headers=first.map(v=>String(v).trim().replace(/^Variant Compare[- ]At Price$/i,'Variant Compare At Price'));
    const required=kind==='Products'?[['ID','Handle'],['Variant Price'],['Variant Compare At Price']]:[['ID'],['Handle'],['Sort: Product ID','Sort: Product Handle']];
    const missing=required.filter(options=>!options.some(k=>headers.includes(k)));
    if(missing.length){setError('Missing columns: '+missing.map(keys=>keys.join(' or ')).join(', '));return}
    if(!data.length){setError('This worksheet has no data rows.');return}
    change(data.map(cells=>Object.fromEntries(headers.map((k,i)=>[k,String(cells[i]??'').trim()]))));
  }
  function remove(){
    change([]);setFile('');setBook(undefined);setSheet('');setError('');setSample([]);setCount(0);
    if(picker.current)picker.current.value='';
  }
  async function upload(f:File){
    remove();setFile(f.name);lock(true);
    try{
      const wb=XLSX.read(await f.arrayBuffer(),{type:'array',raw:true});setBook(wb);
      const name=wb.SheetNames.find(n=>n.trim().toLowerCase()===kind.toLowerCase()) || (wb.SheetNames.length===1?wb.SheetNames[0]:'');
      selectSheet(wb,name);
      if(!name)setError('Choose the worksheet containing your '+kind.toLowerCase()+' export.');
    }catch{setError('This file could not be read. Choose an Excel or CSV export.')}finally{lock(false)}
  }
  return <article className={'upload '+kind.toLowerCase()}><h3>{kind} export</h3>
    <p>{kind==='Products'?'Product types and variant prices':'Collection identities and linked products'}</p>
    <input hidden ref={picker} type="file" accept=".xls,.xlsx,.csv" aria-label={kind+' file'} onChange={e=>{const f=e.target.files?.[0];if(f)void upload(f)}}/>
    <div className="filebox">{file?<strong>{file}</strong>:<span>Excel or CSV</span>}
    <button disabled={busy} onClick={()=>picker.current?.click()}>{file?'Replace file':'Choose file'}</button></div>
    {book&&<label className="sheet">Worksheet<select disabled={busy} value={sheet} onChange={e=>selectSheet(book,e.target.value)}><option value="">Select worksheet</option>{book.SheetNames.map(n=><option key={n}>{n}</option>)}</select></label>}
    {sheet && !error && count>0 && <p className="file-ready" role="status">✓ Required columns found · {count.toLocaleString()} data rows</p>}
    {error&&<p className="file-error" role="alert">{error}</p>}
    {file&&<footer>{sheet&&<span>{count.toLocaleString()} rows</span>}<button disabled={!sheet||busy} onClick={()=>dialog.current?.showModal()}>Preview file</button><button className="remove" disabled={busy} onClick={remove}>Remove</button></footer>}
    <dialog ref={dialog} aria-label={kind+' file preview'}><h2>{kind} file preview</h2><p>{file} · {sheet} · Showing {Math.max(0,sample.length-1)} of {count.toLocaleString()} rows</p>
    <div className="grid" tabIndex={0}><table><thead><tr>{sample[0]?.map((v,i)=><th key={i}>{v}</th>)}</tr></thead><tbody>{sample.slice(1).map((row,i)=><tr key={i}>{row.map((v,j)=><td key={j}>{v}</td>)}</tr>)}</tbody></table></div><button onClick={()=>dialog.current?.close()}>Close preview</button></dialog>
  </article>
}
