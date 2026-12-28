export type Row = Record<string,string>;
const types = ['Footwear','Apparel','Accessories','Unknown'];
export function plan(products:Row[], links:Row[], market:string) {
  const ids = new Map<string,Product>(), handles = new Map<string,Product>();
  type Product = {id:string,handle:string,type:string,priced:boolean,sale:boolean,error:string};
  for (const r of products) {
    const id=r.ID || '', handle=r.Handle || '';
    if (!id && !handle) throw Error('A Products row has neither ID nor Handle.');
    const a=ids.get(id), b=handles.get(handle);
    const p=a || b || {id,handle,type:'',priced:false,sale:false,error:''};
    if ((a && b && a!==b) || (id && p.id && id!==p.id) || (handle && p.handle && handle!==p.handle)) throw Error('Conflicting product identifiers: '+(handle||id));
    if(id){ p.id=id; ids.set(id,p); }
    if(handle){ p.handle=handle; handles.set(handle,p); }
    const type=(r.Type || '').toLowerCase();
    if(type && p.type && type!==p.type) p.error='Conflicting product types';
    if(type) p.type=type;
    const price=r['Variant Price'], compare=r['Variant Compare At Price'];
    if(!price && !compare && !r['Variant ID'] && !r['Variant SKU']) continue;
    if(!/^\d+(\.\d+)?$/.test(price || '') || (compare && !/^\d+(\.\d+)?$/.test(compare))) p.error='Invalid variant price';
    else { p.priced=true; p.sale ||= Boolean(compare) && Number(compare)>Number(price); }
  }
  type Entry={id:string,handle:string,old:number,group:number,label:string,issue:string};
  type Collection={id:string,handle:string,rows:Entry[],errors:string[],warnings:string[],count:string,seen:Set<string>};
  const groups=new Map<string,Collection>(), owners=new Map<string,string>();
  for(const r of links){
    if(!r.ID || !r.Handle || !/^\d+$/.test(r.ID)) throw Error('Each collection row needs its original collection ID and handle.');
    const c=groups.get(r.ID) || {id:r.ID,handle:r.Handle,rows:[],errors:[],warnings:[],count:'',seen:new Set<string>()} as Collection;
    if(c.handle!==r.Handle || (owners.has(r.Handle) && owners.get(r.Handle)!==r.ID)) throw Error('Conflicting collection identifiers: '+r.Handle);
    groups.set(c.id,c); owners.set(c.handle,c.id);
    if(r['Products Count']) c.count=r['Products Count'];
    const id=r['Sort: Product ID'],handle=r['Sort: Product Handle'];
    if(!id && !handle){ if(r['Sort: Position']) c.errors.push('Position without product identifier'); continue; }
    const p=ids.get(id)||handles.get(handle);
    const key=p?.id || p?.handle || id || handle;
    if(c.seen.has(key)) c.errors.push('Duplicate link: '+key);
    c.seen.add(key);
    if(!p || (id && p.id && id!==p.id) || (handle && p.handle && handle!==p.handle)) c.errors.push('Unmatched link: '+(handle||id));
    else if(!p.priced || p.error) c.errors.push(key+' · '+(p.error||'Missing variant price'));
    const index=types.findIndex(t=>t.toLowerCase()===p?.type);
    const category=index<0?3:index;
    const pos=r['Sort: Position'];
    if(pos && !Number.isFinite(Number(pos))) c.errors.push('Invalid position: '+pos);
    c.rows.push({id:id||p?.id||'',handle:handle||p?.handle||'',old:pos?Number(pos):NaN,group:(p?.sale?4:0)+category,label:(p?.sale?'Sale ':'Regular ')+types[category],issue:category===3?'Review type: '+(p?.type||'missing'):''});
  }
  for(const c of groups.values()){
    if(!c.rows.length)c.errors.push('No linked products exported.');
    if(c.rows.every(r=>isNaN(r.old))) c.rows.forEach((r,i)=>r.old=i+1);
    else if(c.rows.some(r=>isNaN(r.old))) c.errors.push('Some linked products have no position.');
    if(c.count && Number(c.count)!==c.rows.length)c.warnings.push('Export reports '+c.count+' products but contains '+c.rows.length+' links.');
    if(c.id==='519563149443'){
      if(market!=='SG')c.errors.push('This test collection belongs to Vans SG.');
      if(c.rows.length===509)c.warnings.push('Previous SG storefront count: 512. These 509 links leave three items unresolved.');
    }
    if(c.rows.length>250)c.warnings.push('Matrixify warned that ordering beyond 250 products may be inaccurate. Verify the storefront after manual import.');
    c.rows.sort((a,b)=>a.group-b.group || a.old-b.old);
  }
  return [...groups.values()];
}
