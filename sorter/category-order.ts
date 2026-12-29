export const defaultOrder = [0,1,2,4,5,6];
export const names = ['Regular Footwear','Regular Apparel','Regular Accessories','Regular Unknown','Sale Footwear','Sale Apparel','Sale Accessories','Sale Unknown'];

export function moveGroups(order:number[], checked:number[], direction:-1|1){
  const moved=[...order];
  for(let step=0;step<order.length;step++){
    const i=direction===-1?step:order.length-1-step;
    const j=i+direction;
    if(j>=0 && j<moved.length && checked.includes(moved[i]) && !checked.includes(moved[j])){
      [moved[i],moved[j]]=[moved[j],moved[i]];
    }
  }
  return moved;
}

export function arrange<T extends {group:number}>(rows:T[],order:number[]){
  const groups=[...order];
  for(const unknown of [3,7]){
    const last=groups.reduce((found,group,i)=>Math.floor(group/4)===Math.floor(unknown/4)?i:found,-1);
    groups.splice(last+1,0,unknown);
  }
  return [...rows].sort((a,b)=>groups.indexOf(a.group)-groups.indexOf(b.group));
}
