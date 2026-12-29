import type {WorkBook} from 'xlsx';
import type {Row} from './engine';
export type Upload = {file:string; book?:WorkBook; sheet:string; sample:string[][]; count:number; error:string};
export type Draft = {orders?:Record<string,number[]>;market:string;products:Row[];links:Row[];selected:string[];ack:boolean;review:boolean;uploads:Record<string,Upload>};
let connection:Promise<IDBDatabase>;
function database(){
  return connection ??= new Promise((resolve,reject)=>{
    const request=indexedDB.open('dotcom-collection-sorter',1);
    request.onupgradeneeded=()=>request.result.createObjectStore('draft');
    request.onsuccess=()=>resolve(request.result);
    request.onerror=()=>reject(request.error);
  });
}
export async function loadDraft():Promise<Draft|undefined>{
  const db=await database();
  return new Promise((resolve,reject)=>{
    const request=db.transaction('draft').objectStore('draft').get('current');
    request.onsuccess=()=>resolve(request.result);
    request.onerror=()=>reject(request.error);
  });
}
export async function saveDraft(value?:Draft){
  const db=await database();
  return new Promise<void>((resolve,reject)=>{
    const tx=db.transaction('draft','readwrite');
    const store=tx.objectStore('draft');
    if(value)store.put(value,'current');else store.delete('current');
    tx.oncomplete=()=>resolve();tx.onabort=()=>reject(tx.error);
  });
}
