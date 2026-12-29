import {useRef,useState,type PointerEvent} from 'react';
import {defaultOrder,dropGroups,names} from './category-order';
type Product={group:number;handle:string;id:string;old:number;issue:string};
type Props={order:number[];rows:Product[];change:(order:number[])=>void};
export default function CategoryEditor({order,rows,change}:Props){
  const [checked,setChecked]=useState<number[]>([]);
  const [target,setTarget]=useState<{group:number;after:boolean}|null>(null);
  const [preview,setPreview]=useState<number|null>(null);
  const list=useRef<HTMLOListElement>(null),dialog=useRef<HTMLDialogElement>(null);
  const counts=rows.reduce<number[]>((totals,row)=>{totals[row.group]++;return totals},Array(8).fill(0));
  const visible=order.filter(g=>counts[g]);
  function destination(e:PointerEvent){
    const row=document.elementFromPoint(e.clientX,e.clientY)?.closest<HTMLElement>('[data-category-row]');
    if(!row || !list.current?.contains(row))return null;
    const bounds=row.getBoundingClientRect();
    return {group:Number(row.dataset.categoryRow),after:e.clientY>bounds.top+bounds.height/2};
  }
  function move(group:number,to:number,after:boolean){
    const next=dropGroups(order,checked.includes(group)?checked:[group],to,after);
    if(next.some((v,i)=>v!==order[i]))change(next);
  }
  function open(group:number){
    setPreview(group);dialog.current?.showModal();
  }
  return <div className="category-editor"><h3>Category order</h3>
    <p>Drag a handle to change the order. Tick categories to drag them together. With a handle focused, use the up and down arrow keys.</p>
    <ol ref={list}>{visible.map((g,i)=><li key={g} data-price={g<4?'regular':'sale'} data-category-row={g} className={'sort-category '+(target?.group===g?(target.after?'drop-after':'drop-before'):'')}>
      <button className="grip" aria-label={'Drag '+names[g]} onPointerDown={e=>{if(e.button===0 && e.isPrimary)e.currentTarget.setPointerCapture(e.pointerId)}}
        onPointerMove={e=>{if(e.currentTarget.hasPointerCapture(e.pointerId))setTarget(destination(e))}}
        onPointerUp={e=>{if(e.currentTarget.hasPointerCapture(e.pointerId)){const hit=destination(e);if(hit)move(g,hit.group,hit.after)}setTarget(null)}}
        onLostPointerCapture={()=>setTarget(null)}
        onKeyDown={e=>{
          if(e.key!=='ArrowUp'&&e.key!=='ArrowDown')return;
          e.preventDefault();
          const down=e.key==='ArrowDown',moving=checked.includes(g)?checked:[g];
          const peers=down?visible.slice(i+1):visible.slice(0,i).reverse();
          const peer=peers.find(v=>!moving.includes(v));
          if(peer!==undefined)move(g,peer,down);
        }}><svg width="20" height="22" viewBox="0 0 20 22" aria-hidden="true" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="m7 6 3-3 3 3M4 10h12M4 13h12m-9 4 3 3 3-3"/></svg></button>
      <label><input type="checkbox" checked={checked.includes(g)} onChange={e=>setChecked(e.target.checked?[...checked,g]:checked.filter(x=>x!==g))}/><span>{i+1}</span><strong>{names[g]}</strong></label>
      <button className="category-preview" onClick={()=>open(g)} aria-label={'Preview '+names[g]}>Preview ({counts[g]})</button>
    </li>)}</ol>
    {[3,7].filter(g=>counts[g]).map(g=><button key={g} onClick={()=>open(g)}>Preview {names[g]} ({counts[g]})</button>)}
    {(counts[3]>0||counts[7]>0)&&<p>Unknown types stay after the other categories in their price group.</p>}
    <button disabled={order.every((g,i)=>g===defaultOrder[i])} onClick={()=>change(defaultOrder)}>Restore default order</button>
    <dialog ref={dialog} className="category-dialog" aria-label="Category product preview" onClose={()=>setPreview(null)}>
      {preview!==null&&<><h3>{names[preview]}</h3><p>{counts[preview]} products · Positions in the full collection</p>
      <div className="grid" tabIndex={0}><table><thead><tr><th>New position</th><th>Old position</th><th>Product</th><th>Validation</th></tr></thead>
      <tbody>{rows.map((r,i)=>r.group===preview&&<tr key={i}><td>{i+1}</td><td>{r.old||'—'}</td><td>{r.handle||r.id}</td><td>{r.issue||'—'}</td></tr>)}</tbody></table></div></>}
      <button onClick={()=>dialog.current?.close()}>Close preview</button>
    </dialog>
  </div>
}
