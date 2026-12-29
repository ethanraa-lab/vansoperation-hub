export const defaultOrder = [0,1,2,4,5,6];
export const names = ['Regular Footwear','Regular Apparel','Regular Accessories','Regular Unknown','Sale Footwear','Sale Apparel','Sale Accessories','Sale Unknown'];

export function dropGroups(order:number[], moving:number[], target:number, after:boolean){
  if(moving.includes(target) || !order.includes(target))return order;
  const result=order.filter(g=>!moving.includes(g));
  result.splice(result.indexOf(target)+Number(after),0,...order.filter(g=>moving.includes(g)));
  return result;
}

export function arrange<T extends {group:number}>(rows:T[],order:number[]){
  const groups=[...order];
  for(const unknown of [3,7]){
    const last=groups.reduce((found,group,i)=>Math.floor(group/4)===Math.floor(unknown/4)?i:found,-1);
    groups.splice(last+1,0,unknown);
  }
  return [...rows].sort((a,b)=>groups.indexOf(a.group)-groups.indexOf(b.group));
}
