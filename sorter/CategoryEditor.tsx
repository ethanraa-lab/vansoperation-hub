import {useState} from 'react';
import {defaultOrder,moveGroups,names} from './category-order';
type Props={order:number[];rows:{group:number}[];change:(order:number[])=>void};
export default function CategoryEditor({order,rows,change}:Props){
  const [checked,setChecked]=useState<number[]>([]);
  const counts=rows.reduce<number[]>((totals,row)=>{totals[row.group]++;return totals},Array(8).fill(0));
  const visible=order.filter(g=>counts[g]);
  function shifted(direction:-1|1){
    const moved=moveGroups(visible,checked,direction);
    let i=0;
    return order.map(g=>counts[g]?moved[i++]:g);
  }
  return <div className="category-editor"><h3>Category order</h3>
    <p>Tick one or more categories, then move them up or down. The top category appears first.</p>
    <ol>{visible.map((g,i)=><li key={g}><label><input type="checkbox" checked={checked.includes(g)} onChange={e=>setChecked(e.target.checked?[...checked,g]:checked.filter(x=>x!==g))}/><span>{i+1}</span><strong>{names[g]}</strong><small>{counts[g]} products</small></label></li>)}</ol>
    {(counts[3]>0||counts[7]>0)&&<p>Unknown types stay after the other categories in their price group.</p>}
    <div className="category-actions">{([-1,1] as const).map(d=><button key={d} disabled={shifted(d).every((g,i)=>g===order[i])} onClick={()=>change(shifted(d))}>{d===-1?'↑ Move up':'↓ Move down'}</button>)}<button disabled={order.every((g,i)=>g===defaultOrder[i])} onClick={()=>change(defaultOrder)}>Restore default order</button></div>
  </div>
}
