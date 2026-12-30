function localImage(url) {
  return typeof url === 'string' && /^data:image\/(?:png|jpeg|webp);base64,/i.test(url);
}
function importProductImages(product) {
  const picker = document.createElement('input');
  picker.type = 'file';
  picker.accept = 'image/png,image/jpeg,image/webp';
  picker.multiple = true;
  picker.onchange = async () => {
    const revision = batchRevision;
    let added = 0;
    let skipped = 0;
    busy++;
    try {
      for (const file of picker.files) {
        try {
          const src = await new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = () => resolve(reader.result);
            reader.onerror = () => reject(reader.error);
            reader.readAsDataURL(file);
          });
          if (!localImage(src)) throw Error('Unsupported format');
          const image = new Image();
          image.src = src;
          await image.decode();
          if (revision !== batchRevision || !products.includes(product)) return;
          if (product.images.includes(src)) { skipped++; continue; }
          product.images.push(src);
          added++;
        } catch { skipped++; }
      }
      say(added+' images imported for '+product.code+'. '+skipped+' skipped. Add a hosted URL to each local image before Excel export.');
      if (added) window.Runs?.add('Imported local product images', {items:added});
    } finally { busy--; render(); }
  };
  picker.click();
}
async function linkLocalImage(product, index) {
  const original = product.images[index];
  const answer = window.prompt('Paste the public HTTPS URL of this uploaded image.');
  if (!answer?.trim()) return;
  const url = answer.trim();
  if (!safe(url)) return say('Enter a public HTTPS image URL.');
  busy++;
  try {
    if (!await check(url)) return say('The hosted image could not be loaded.');
    const current = product.images.indexOf(original);
    if (current < 0 || !products.includes(product)) return;
    if (product.images.includes(url)) return say('This URL already belongs to another view.');
    product.images[current] = url;
    say('Hosted URL saved for '+product.code+'.');
  } finally { busy--; render(); }
}
function missingImageRows(products) {
  const codesWithImages = new Set(products.filter(product => product.images.length).map(product => product.code));
  const handles = new Map();
  for (const {code, handle} of products) {
    if (code && !codesWithImages.has(code) && !handles.get(code)) handles.set(code, handle || '');
  }
  return Array.from(handles, ([code, handle]) => [code, handle]);
}
function exportFilename(date=new Date()){
  const day=String(date.getDate()).padStart(2,'0');
  const month=String(date.getMonth()+1).padStart(2,'0');
  const year=String(date.getFullYear()).slice(-2);
  return '('+day+month+year+') Vans_Product_Image.xlsx';
}
const listingBatchKey = 'vans-listing-image-batch';
let listingBatch = false;
const browserOnly = location.protocol === 'file:' || location.hostname.endsWith('.github.io');
function receiveListingBatch() {
  const fragment = new URLSearchParams(location.hash.slice(1));
  if (!fragment.has('listing-images')) return;
  try { history.replaceState(null, '', location.href.split('#')[0]); } catch {}
  try {
    const batch = JSON.parse(fragment.get('listing-images'));
    if (!Array.isArray(batch) || !batch.length || !batch.every(item =>
      typeof item.handle === 'string' && item.handle.trim() &&
      typeof item.code === 'string' && /^VN[A-Z0-9]+$/.test(item.code)
    )) throw new Error('Invalid listing batch');
    const previous = new Map((listingBatch ? products : []).map(product =>
      [JSON.stringify([product.handle, product.code]), product]));
    listingBatch = true;
    products = batch.map(({handle, code}) =>
      previous.get(JSON.stringify([handle, code])) || {handle, code, images: []});
    render();
    window.Runs?.add('Received listing products', { items: products.length });
    say('Loaded ' + products.length + ' products from Listing Hub. Searching for missing images in this batch.');
    return true;
  } catch {
    say('The Listing Hub batch could not be read. Open it again from Listing Hub.');
  }
}
const $=s=>document.querySelector(s);let products=[],book,importRows=[],urlProduct,busy=0;const candidates=new Map();let configuration=null;try{
  const savedBatch = sessionStorage.getItem(listingBatchKey);
  listingBatch = savedBatch !== null;
  products = JSON.parse(listingBatch ? savedBatch : localStorage.getItem('vans-workbench-v1') || '[]');
}catch{}const escape=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));const safe=u=>{try{return new URL(u).protocol==='https:'}catch{return false}};function say(s){$('#status').textContent=s}function save(){try{if (listingBatch) sessionStorage.setItem(listingBatchKey, JSON.stringify(products)); else localStorage.setItem('vans-workbench-v1',JSON.stringify(products))}catch{say('Browser storage is full. Save a workspace JSON copy.')}}function rows(){return products.flatMap(p=>p.images.map((x,i)=>({'Handle':p.handle,'Item Code':p.code,'Image Position':i+1,'Image Src':x,'Image Alt Text':p.code+'- '+(i===0?'hero view':'Alt '+i)})))}function render(){save();const missingExportButton=$('#export-missing-images');if(missingExportButton)missingExportButton.disabled=busy>0||!missingImageRows(products).length;const batchButton=$('#search-missing');if(batchButton)batchButton.disabled=busy>0||!products.some(p=>!p.images.length);$('#add').disabled=busy>0;$('#new-batch').disabled=busy>0;$('#import').disabled=busy>0;$('#file').disabled=busy>0;$('#restore').disabled=busy>0;$('#counts').textContent=products.length+' products · '+rows().length+' images';$('#export').disabled=!rows().length||busy>0;const filter=$('#filter').value.toLowerCase();$('#products').innerHTML=products.length?products.filter(p=>p.code.toLowerCase().includes(filter)).map(p=>{let n=products.indexOf(p);return `<section class="panel product"><div class="producthead"><span class="code">${escape(p.code)}</span><span class="tag">${p.images.length} views</span><label style="margin:0;flex:1">Handle<input data-handle="${n}" value="${escape(p.handle)}" aria-label="Handle for ${escape(p.code)}"></label></div>${p.status?`<p class="muted" role="status">${escape(p.status)}</p>`:""}${p.images.length?`<div class="grid">${p.images.map((u,i)=>`<article class="imagecard" draggable="true" data-p="${n}" data-i="${i}"><span class="badge">${i===0?'01 / HERO':String(i+1).padStart(2,'0')+' / ALT '+i}</span><img src="${escape(u)}" alt="${escape(p.code)} view ${i+1}"><div class="meta">${localImage(u)?`<button data-action="host" data-p="${n}" data-i="${i}">Add hosted URL</button>`:`<div class="source" title="${escape(u)}">${escape(u)}</div>`}<div class="actions"><button data-action="left" data-p="${n}" data-i="${i}" ${!i?'disabled':''} aria-label="Move image earlier">←</button><button data-action="right" data-p="${n}" data-i="${i}" ${i===p.images.length-1?'disabled':''} aria-label="Move image later">→</button><button data-action="hero" data-p="${n}" data-i="${i}" ${!i?'disabled':''}>Hero</button><button data-action="delete" data-p="${n}" data-i="${i}" aria-label="Delete image">×</button></div></div></article>`).join('')}</div>`:`<p class="muted">No images added yet. ${escape(p.status||'Try lookup or add direct image URLs.')}</p>`}${candidateMarkup(p,n)}<div class="productfoot"><button data-action="import-image" data-p="${n}">Import image</button><button data-action="lookup" data-p="${n}">⌕ Search images</button><button data-action="urls" data-p="${n}">+ Image URLs</button><button data-action="cdn" data-p="${n}">Search regional galleries</button><a target="_blank" rel="noopener" href="https://www.google.com/search?tbm=isch&q=${encodeURIComponent('Vans '+p.code)}"><button>Search Google Images ↗</button></a><button data-action="remove" data-p="${n}">Remove product</button></div></section>`}).join(''):'<section class="panel empty"><div class="icon">▧</div><h2>Your next image batch starts here.</h2><p>Add item codes or upload a catalog to create your workspace.</p><p class="muted" style="margin-top:16px">Drag images to reorder, or use the arrows. The first image becomes your hero.</p></section>';if(isPreviewOpen())preview()}function get(code,handle){code=String(code).trim().toUpperCase();let p=products.find(p=>p.code===code);if(!p){p={code,handle:handle||code.toLowerCase(),images:[]};products.push(p)}else if(handle)p.handle=String(handle);return p}function check(url){return new Promise(resolve=>{if(!safe(url))return resolve(false);const im=new Image();let timer=setTimeout(()=>{im.src='';resolve(false)},10000);im.onload=()=>{clearTimeout(timer);resolve(im.naturalWidth>50&&im.naturalHeight>50)};im.onerror=()=>{clearTimeout(timer);resolve(false)};im.src=url})}async function addUrls(p,urls,validate=check){for(let i=0;i<urls.length;i+=4){const batch=urls.slice(i,i+4);const valid=await Promise.all(batch.map(u=>!p.images.includes(u)?validate(u):false));batch.forEach((u,j)=>{if(valid[j]&&!p.images.includes(u))p.images.push(u)})}}// Gallery URLs from the official Vans US product page, in display order.
const officialVansGalleries = new Map([
  ["VN000MP6BLK", [
    "https://assets.vans.com/images/t_img/c_fill%2Cg_center%2Cf_auto%2Ch_573%2Ce_unsharp_mask%3A100%2Cw_458/dpr_2.0/v1740197656/VN000MP6BLK-HERO/Bail-Shoulder-Bag-VANS-HERO.png",
    "https://assets.vans.com/images/t_img/c_fill%2Cg_center%2Cf_auto%2Ch_573%2Ce_unsharp_mask%3A100%2Cw_458/dpr_2.0/v1740197640/VN000MP6BLK-ALT1/Bail-Shoulder-Bag-VANS-ALT1.png",
    "https://assets.vans.com/images/t_img/c_fill%2Cg_center%2Cf_auto%2Ch_573%2Ce_unsharp_mask%3A100%2Cw_458/dpr_2.0/v1740197642/VN000MP6BLK-ALT2/Bail-Shoulder-Bag-VANS-ALT2.png",
    "https://assets.vans.com/images/t_img/c_fill%2Cg_center%2Cf_auto%2Ch_573%2Ce_unsharp_mask%3A100%2Cw_458/dpr_2.0/v1740197642/VN000MP6BLK-ALT3/Bail-Shoulder-Bag-VANS-ALT3.png",
    "https://assets.vans.com/images/t_img/c_fill%2Cg_center%2Cf_auto%2Ch_573%2Ce_unsharp_mask%3A100%2Cw_458/dpr_2.0/v1740197644/VN000MP6BLK-ALT4/Bail-Shoulder-Bag-VANS-ALT4.png"
  ]]
]);
const vansMalaysiaGalleries = new Map([
  ["VN000MP6BLK", [
    "https://vans.com.my/cdn/shop/files/vans_d400305b-1028-4b89-be98-772123b76765.jpg?v=1794278072&width=1600",
    "https://vans.com.my/cdn/shop/files/vans_5896099e-ebce-46fc-b99f-d5dc9bc815d1.jpg?v=1794278071&width=1600",
    "https://vans.com.my/cdn/shop/files/vans_148f09a4-08b0-4aa3-b792-db4ea1f86590.jpg?v=1794278071&width=1600",
    "https://vans.com.my/cdn/shop/files/vans_fd51f51e-7359-489a-9cfc-9e11f746d4a1.jpg?v=1794278071&width=1600",
    "https://vans.com.my/cdn/shop/files/vans_25aa94e1-c946-448a-8e44-a826361eeb99.jpg?v=1794278072&width=1600",
    "https://vans.com.my/cdn/shop/files/vans_176c43ad-d0a0-4e6d-bd4e-fa7641a4a61a.jpg?v=1794278072&width=1600"
  ]]
]);


const placeholderReference=[238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 237, 218, 229, 206, 204, 204, 204, 204, 216, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 192, 187, 168, 182, 177, 178, 170, 204, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 214, 155, 166, 163, 161, 158, 171, 196, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 234, 213, 215, 214, 216, 215, 212, 223, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238, 238];
function placeholderPixels(data){let total=0,bad=0;for(let i=0;i<placeholderReference.length;i++){const grey=(data[i*4]+data[i*4+1]+data[i*4+2])/3;const delta=Math.abs(grey-placeholderReference[i]);total+=delta;if(delta>25)bad++;}return total/placeholderReference.length<4&&bad<30;}
async function checkRegionalImage(url){
 if(!safe(url))return false;
 return new Promise(resolve=>{
 const image=new Image();const official=/^https:\/\/(assets\.vans\.(com|eu)|img\.vans\.com)\//.test(url);
 const timer=setTimeout(()=>{image.src='';resolve(false)},10000);
 if(official)image.crossOrigin='anonymous';
 image.onerror=()=>{clearTimeout(timer);resolve(false)};
 image.onload=()=>{clearTimeout(timer);if(image.naturalWidth<=50||image.naturalHeight<=50)return resolve(false);
 // Australia serves a fixed 412 x 515 fallback for unavailable images.
 if(['www.vans.com.au','www.vans.co.nz'].includes(new URL(url).hostname)&&image.naturalWidth===412&&image.naturalHeight===515)return resolve(false);
 if(!official)return resolve(true);
 try{const canvas=document.createElement('canvas');canvas.width=32;canvas.height=40;const ctx=canvas.getContext('2d',{willReadFrequently:true});ctx.drawImage(image,0,0,32,40);resolve(!placeholderPixels(ctx.getImageData(0,0,32,40).data));}catch{resolve(false);}
 };image.src=url;
 });
}

function australiaImages(code){
 const base='https://www.vans.com.au/media/catalog/product/v/n/';
 // Verified gallery filenames: Australian galleries do not share one naming convention.
 const galleries={VN000DC4BA2:['vn000dc4ba2_blk_01_1.jpg','vn000dc4ba2_blk_02_1.jpg','vn000dc4ba2_blk_03_1.jpg','vn000dc4ba2_blk_04_1.jpg','vn000dc4ba2_blk_05_1.jpg','vn000dc4ba2_blk_06_1.jpg'],VN000CXZBKA:['vn000cxzbka_blk_01_1.jpg','vn000cxzbka_blk_02_1.jpg','vn000cxzbka_blk_03_1.jpg','vn000cxzbka_blk_04_1.jpg','vn000cxzbka_blk_05_1.jpg','vn000cxzbka_blk_06_1.jpg'],VN000D49BZW:['vn000d49bzw_blk_01_1.jpg','vn000d49bzw_blk_02_1.jpg','vn000d49bzw_blk_03_1.jpg','vn000d49bzw_blk_04_1.jpg','vn000d49bzw_blk_05_1.jpg','vn000d49bzw_blk_06_1.jpg','vn000d49bzw_blk_02.jpg','vn000d49bzw_blk_01.jpg'],VN000D0SCKK:['vn000d0sckk_bkw_01.jpg','vn000d0sckk_bkw_02.jpg','vn000d0sckk_bkw_03.jpg','vn000d0sckk_bkw_04.jpg','vn000d0sckk_bkw_05.jpg','vn000d0sckk_bkw_06.jpg'],VN0009QJKOU:['vn0009qjkou_blk_01_1.jpg','vn0009qjkou_blk_02_1.jpg','vn0009qjkou_blk_04_1.jpg','vn0009qjkou_blk_03_1.jpg','vn0009qjkou_blk_05_1.jpg','vn0009qjkou_blk_06_1.jpg'],VN0A2Z4ABA2:['vn0a2z4aba2_blk_01_1.jpg','vn0a2z4aba2_blk_02_1.jpg','vn0a2z4aba2_blk_04_1.jpg','vn0a2z4aba2_blk_03_1.jpg','vn0a2z4aba2_blk_05_1.jpg','vn0a2z4aba2_blk_06_1.jpg','vn0a2z4aba2_blk_02.jpg','vn0a2z4aba2_blk_01.jpg']};
 const filenames=galleries[code]||Array.from({length:10},(_,i)=>code.toLowerCase()+'-alt'+(40+i)+'.jpg');
 return filenames.map(name=>base+name+'?width=1000');
}

async function australasiaImages(code,host){
 // Only full style codes are used; never remove colour digits or use partial matches.
 code=String(code).trim().toUpperCase();
 if(!/^VN[A-Z0-9]{6,14}$/.test(code))return [];
 const base='https://'+host+'/media/catalog/product/v/n/',lower=code.toLowerCase();
 if(host==='www.vans.com.au'){
  const known=australiaImages(code);
  // Retain galleries verified directly against product pages.
  if(known.some(url=>!url.includes('-alt')))return known;
 }
 const families=[
  n=>lower+'-alt'+(39+n)+'.jpg',
  n=>lower+'_blk_'+String(n).padStart(2,'0')+'_1.jpg',
  n=>lower+'_blk_'+String(n).padStart(2,'0')+'.jpg',
  n=>lower+'_bkw_'+String(n).padStart(2,'0')+'.jpg',
  n=>lower+'_bkw_'+String(n).padStart(2,'0')+'_1.jpg'
 ];
 const found=[];
 for(let i=0;i<families.length;i+=4){
  const group=families.slice(i,i+4);
  const ok=await Promise.all(group.map(f=>checkRegionalImage(base+f(1)+'?width=1000')));
  group.forEach((f,j)=>{if(ok[j])found.push(...Array.from({length:8},(_,n)=>base+f(n+1)+'?width=1000'));});
 }
 return [...new Set(found)];
}

function regionalSources(code){
 const views=['HERO',...Array.from({length:8},(_,i)=>'ALT'+(i+1))];
 return [
 {label:'US',urls:views.map(v=>'https://assets.vans.com/images/t_img/f_auto,q_auto,w_1000/'+code+'-'+v+'/vans.png')},
 {label:'Europe / UK / Finland',urls:views.map(v=>'https://assets.vans.eu/images/t_img/f_auto,q_auto,w_1000/'+code+'-'+v+'/vans.jpg')},
 {label:'Australia',resolve:()=>australasiaImages(code,'www.vans.com.au')},
 {label:'New Zealand',resolve:()=>australasiaImages(code,'www.vans.co.nz')},
 {label:'Korea',urls:views.map(v=>'https://img.vans.com/image/upload/t_Vans-Korea-gallery-660x660px/'+code+'-'+v+'.jpg')},
 {label:'Japan',urls:Array.from({length:10},(_,i)=>'https://img.vans.com/image/upload/t_Vans-Japan-NormalPDP-1600x2000px/'+code+'-ALT'+(40+i)+'.jpg')}
 ];
}
async function cdnLookup(product, renderChanges = true) {
  busy++;
  product.status = "Checking Vans image addresses…";
  if (renderChanges) render();
  try {
    const code = product.code.trim().toUpperCase();
    if (!/^VN[A-Z0-9]{6,14}$/.test(code)) {
      product.status = "Enter a Vans style code or add direct image URLs.";
      return;
    }

    const sources = regionalSources(code);
    sources.unshift(
      { label: "Known Vans MY gallery", urls: vansMalaysiaGalleries.get(code) || [] },
      { label: "Known Vans US gallery", urls: officialVansGalleries.get(code) || [] }
    );
    const found = [];
    for (const source of sources) {
      product.status = "Checking " + source.label + " images…";
      if (renderChanges) render();
      const before = product.images.length;
      const urls = source.resolve ? await source.resolve() : source.urls;
      await addUrls(product, urls, checkRegionalImage);
      if (product.images.length > before) found.push(source.label);
    }
    product.status = found.length
      ? "Images found from " + found.join(", ") + ". Review colour and remove repeated views before export."
      : "No new images loaded from the supported Vans filename formats. You can add direct image URLs.";
  } catch {
    product.status = "The regional search could not finish. Retry or add direct image URLs.";
  } finally {
    busy--;
    if (renderChanges) render();
  }
}

$('#add').onclick=async()=>{if(busy)return;let codes=[...new Set($('#codes').value.split(/[\n,;\t]+/).map(s=>s.trim()).filter(Boolean))];if(!codes.length)return say('Paste at least one item code.');$('#codes').value='';for(let code of codes){let p=get(code);await lookup(p)}say(browserOnly ? 'Image checks finished. Review any images found and add missing views as needed.' : 'Search finished. Review candidates under each product; click Keep for the images you want.')};$('#filter').oninput=render;$('#products').onchange=e=>{if(e.target.dataset.handle!==undefined){products[+e.target.dataset.handle].handle=e.target.value.trim();save();window.Runs?.add('Edited a product handle', { items: 1 })}};$('#products').onclick=async e=>{if(busy)return;const b=e.target.closest('[data-action]');if(!b)return;let p=products[+b.dataset.p],i=+b.dataset.i,a=b.dataset.action;if(a==='import-image')return importProductImages(p);if(a==='host')return linkLocalImage(p,i);if(a==='lookup')return lookup(p);if(a==='cdn')return cdnLookup(p);if(a==='keep'){const r=candidates.get(p.code)?.[i];if(!r)return;busy++;render();if(await check(r.url)){if(!p.images.includes(r.url))p.images.push(r.url);window.Runs?.add('Kept an image', { items: 1 });say('Image kept. Move it first to make it the hero.')}else say('The original image could not load. It was not added to the export.');busy--;render();return}if(a==='dismiss'){candidates.get(p.code)?.splice(i,1);window.Runs?.add('Dismissed an image candidate', { items: 1 });render();return}if(a==='urls'){urlProduct=p;$('#urltext').value='';$('#urls').showModal();return}if(a==='remove')products.splice(+b.dataset.p,1);if(a==='delete')p.images.splice(i,1);if(a==='hero')p.images.unshift(...p.images.splice(i,1));if(a==='left'&&i>0)[p.images[i-1],p.images[i]]=[p.images[i],p.images[i-1]];if(a==='right'&&i<p.images.length-1)[p.images[i+1],p.images[i]]=[p.images[i],p.images[i+1]];
const activity = { remove: 'Removed a product', delete: 'Removed an image', hero: 'Changed the hero image', left: 'Reordered images', right: 'Reordered images' }[a];
if (activity) window.Runs?.add(activity, { items: 1 });
render()};let dragged;$('#products').ondragstart=e=>{if(busy){e.preventDefault();return;}let t=e.target.closest('[draggable]');if(t){dragged={p:+t.dataset.p,i:+t.dataset.i};e.dataTransfer.setData('text/plain','image')}};$('#products').ondragover=e=>e.preventDefault();$('#products').ondrop=e=>{if(busy){e.preventDefault();return;}e.preventDefault();let t=e.target.closest('[draggable]');if(t&&dragged&&+t.dataset.p===dragged.p){let p=products[dragged.p];p.images.splice(+t.dataset.i,0,...p.images.splice(dragged.i,1));window.Runs?.add('Reordered images', { items: 1 });render()}dragged=null};$('#cancelurls').onclick=()=>$('#urls').close();$('#saveurls').onclick=async()=>{const p=urlProduct,urls=$('#urltext').value.split(/\s+/).filter(Boolean);$('#urls').close();busy++;render();let before=p.images.length;await addUrls(p,urls);busy--;window.Runs?.add('Checked manual image URLs', { items: p.images.length - before });say((p.images.length-before)+' images added. Invalid, duplicate or blocked URLs were skipped.');render()};function isPreviewOpen() {
  const panel = $('#previewpanel');
  return panel instanceof HTMLDialogElement ? panel.open : !panel.hidden;
}
function preview(){if(!rows().length){$('#rows').textContent='No retained images to export yet.';return;}$('#rows').innerHTML='<table><thead><tr>'+['Handle','Item Code','Image Position','Image Src','Image Alt Text'].map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+rows().map(r=>'<tr>'+Object.values(r).map(v=>'<td>'+escape(localImage(v)?'Local image · hosted URL needed':v)+'</td>').join('')+'</tr>').join('')+'</tbody></table>'}$('#preview').onclick=()=>{const panel = $('#previewpanel');preview();if(panel instanceof HTMLDialogElement){if(!panel.open)panel.showModal();}else{panel.hidden=!panel.hidden;}if(isPreviewOpen())window.Runs?.add('Previewed image export', { items: rows().length })};$('#export').onclick=()=>{if(!window.XLSX)return say('Excel library could not load. Please refresh.');if(products.some(p=>p.images.some(localImage)))return say('Choose Add hosted URL on each imported image before exporting to Matrixify.');if(products.some(p=>p.images.length&&!p.handle.trim()))return say('Every product with images needs a handle.');let wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows()),'Products');const file = exportFilename(); saveImageWorkbook(wb, file, "Downloaded image workbook", rows().length)};
const missingExport = $('#export-missing-images');
if (missingExport) missingExport.onclick = () => {
  if (busy) return;
  const missing = missingImageRows(products);
  if (!missing.length) return;
  if (!window.XLSX) return say('Excel library could not load. Please refresh.');
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([['Item Code', 'Handle'], ...missing]);
  XLSX.utils.book_append_sheet(workbook, sheet, 'Missing Images');
  const file = exportFilename().replace('Vans_Product_Image.xlsx', 'Vans_Missing_Images.xlsx');
  saveImageWorkbook(workbook, file, "Downloaded missing image list", missing.length);
};
let catalogFile = '';
let batchRevision = 0;

$('#new-batch').onclick = () => {
  if (busy) return;
  if ((products.length || $('#codes').value.trim()) &&
      !window.confirm('Clear the current image batch and start fresh?')) return;

  batchRevision++;
  products = [];
  candidates.clear();
  book = undefined;
  importRows = [];
  catalogFile = '';
  urlProduct = undefined;
  dragged = null;
  for (const id of ['codes', 'filter', 'file', 'restore', 'urltext']) {
    $('#' + id).value = '';
  }
  const previewPanel = $('#previewpanel');
  if (previewPanel instanceof HTMLDialogElement) previewPanel.close();
  else previewPanel.hidden = true;
  $('#rows').replaceChildren();
  const progress = $('#batch-image-progress');
  progress.hidden = true;
  progress.textContent = '';
  render();
  say('New image batch ready. Add item codes or upload a catalog.');
  window.Runs?.add('Started a new image batch');
  $('#codes').focus();
};

$('#file').onchange=async e=>{const file=e.target.files[0];if(!file)return;const revision=batchRevision;try{const data=await file.arrayBuffer();if(revision!==batchRevision)return;book=XLSX.read(data,{type:'array'});$('#sheet').innerHTML=book.SheetNames.map((n,i)=>`<option value="${i}">${escape(n)}</option>`).join('');mapSheet();$('#mapping').showModal();catalogFile=file.name;window.Runs?.add('Opened catalog for column mapping', { file: file.name, status: 'Awaiting mapping' })}catch{if(revision!==batchRevision)return;window.Runs?.add('Catalog read failed', { file: file.name, status: 'Failed' });say('Could not read this catalog. Use an Excel or CSV file with a header row.')}e.target.value=''};function mapSheet(){importRows=XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[+$('#sheet').value]],{header:1,defval:'',raw:false});let h=importRows[0]||[];for(let id of ['codecol','handlecol','imagecol']){$('#'+id).innerHTML=(id==='codecol'?'':'<option value="">None</option>')+h.map((n,i)=>`<option value="${i}">${escape(n||'Column '+(i+1))}</option>`).join('');let re=id==='codecol'?/item.?code|variant.?sku|^sku$|style.?code/i:id==='handlecol'?/handle/i:/image.?src|image.?url/i;let found=h.findIndex(n=>re.test(n));if(found>=0)$('#'+id).value=found}}$('#sheet').onchange=mapSheet;$('#cancelmap').onclick=()=>$('#mapping').close();$('#import').onclick=async()=>{const c=$('#codecol').value,h=$('#handlecol').value,u=$('#imagecol').value;$('#mapping').close();let pending=new Map();for(let row of importRows.slice(1)){if(!String(row[c]||'').trim())continue;let p=get(row[c],h!==''?String(row[h]||'').trim():undefined);if(!pending.has(p))pending.set(p,[]);if(u!==''&&row[u])pending.get(p).push(...String(row[u]).split(/[\n;]/).map(x=>x.trim()).filter(Boolean))}busy++;render();for(let [p,urls]of pending){if(urls.length)await addUrls(p,urls);else await lookup(p)}busy--;render();window.Runs?.add('Imported image catalog', { items: pending.size, file: catalogFile, status: pending.size ? 'Completed' : 'Needs review' });say('Catalog imported: '+pending.size+' products. Blank codes skipped; repeated codes merged.')};function download(name,text){let a=document.createElement('a'),u=URL.createObjectURL(new Blob([text],{type:'application/json'}));a.href=u;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(u),1000)}$('#backup').onclick=()=>{
  const file = "Vans_Workspace.json";
  const json = JSON.stringify(products, null, 2);
  if (window.HubExports) {
    HubExports.save(new Blob([json], { type: "application/json" }), file, "Saved image workspace", { items: products.length });
  } else {
    download(file, json);
  }
};$('#restore').onchange=async e=>{const file=e.target.files[0];if(!file)return;const revision=batchRevision;try{const text=await file.text();if(revision!==batchRevision)return;const data=JSON.parse(text);if(!Array.isArray(data)||!data.every(p=>typeof p.code==='string'&&typeof p.handle==='string'&&Array.isArray(p.images)&&p.images.every(u=>typeof u==='string'&&(safe(u)||localImage(u)))))throw Error();products=data;render();say('Workspace restored.'); window.Runs?.add('Restored image workspace', { items: products.length, file: file.name })}catch{if(revision!==batchRevision)return;window.Runs?.add('Workspace restore failed', { file: file.name, status: 'Failed' });say('Invalid workspace file. Current workspace was preserved.')}e.target.value=''};render();

function candidateMarkup(p,n){
 const list=candidates.get(p.code)||[];if(!list.length)return '';
 return `<div class="candidates"><h2>Search candidates · ${list.length}</h2><p class="muted">A code mention is a text match, not verification of the product or colour. Check the source before keeping.</p><div class="grid">${list.map((r,i)=>`<article class="candidatecard"><span class="tag">${r.codeMentioned?'Code mentioned':'Check code'}</span><img loading="lazy" src="${escape(r.url)}" alt="${escape(r.title)}"><p>${escape(r.title)}</p><p class="muted">${escape(r.host)} · ${r.width||'?'} × ${r.height||'?'}</p>${r.page?`<a href="${escape(r.page)}" target="_blank" rel="noopener noreferrer">View source page ↗</a>`:''}<div class="actions"><button class="primary" data-action="keep" data-p="${n}" data-i="${i}" ${p.images.includes(r.url)?'disabled':''}>${p.images.includes(r.url)?'Kept':'Keep'}</button><button data-action="dismiss" data-p="${n}" data-i="${i}">Dismiss</button></div></article>`).join('')}</div></div>`;
}
async function lookup(p){
 const started = Date.now();
 if(browserOnly) {
  await cdnLookup(p);
  window.Runs?.add('Checked Vans image addresses', { items: 1, started });
  return;
 }
 busy++;p.status='Searching for product images…';render();
 try{const response=await fetch('/api/images?code='+encodeURIComponent(p.code));const data=await response.json();if(response.status===401){location.replace('/login');return;}if(!response.ok)throw Error(data.error||'Search failed.');candidates.set(p.code,data.results);window.Runs?.add('Searched for product images', { items: 1, started });p.status=data.results.length?`${data.results.length} candidates found. Review and keep the correct images.`:'No image candidates found. Try image URLs or a manual search.';}
 catch(error){p.status=error.message||'Could not reach the search server.';window.Runs?.add('Image search failed', { items: 1, started, status: 'Failed' });}
 finally{busy--;render();}
}
async function configurationStatus(){try{const response=await fetch('/api/config');if(response.status===401){location.replace('/login');return;}if(!response.ok)throw Error();configuration=await response.json();$('#searchconfig').textContent=configuration.imageSearchConfigured?'Image search is configured · Brave Search. Item codes are sent to Brave when you start a search.':'Image search needs setup: add BRAVE_SEARCH_API_KEY to your local .env file, then restart. Catalog image URLs, manual URLs and Excel export work without it.';}catch{$('#searchconfig').textContent='Cannot reach the local server. Start the app using npm start, then open http://localhost:3000.';}}
if(browserOnly){
 $('#logout').hidden = true;
 $('#searchconfig').textContent = 'Checks official Vans image sources in the US, Europe, UK, Finland, Australia, New Zealand, Korea, and Japan. You can also add direct image URLs.';
}else {
 $('#logout').hidden = false;
 configurationStatus();
}

$('#logout').onclick=async()=>{try{const response=await fetch('/api/logout',{method:'POST'});if(!response.ok)throw Error();location.replace('/login');}catch{say('Logout could not complete. Please try again.')}};
if(!browserOnly) window.addEventListener('pageshow',async()=>{try{const response=await fetch('/api/config');if(response.status===401)location.replace('/login');}catch{}});

const searchMissing = $("#search-missing");
async function searchMissingImages() {
  if (busy) return;
  const pending = products.filter(product => !product.images.length);
  if (!pending.length) return;
  const started = Date.now();
  const progress = $("#batch-image-progress");
  let checked = 0;
  let found = 0;
  busy++;
  render();
  progress.hidden = false;
  try {
    for (let index = 0; index < pending.length; index += 2) {
      progress.textContent = "Checking Vans images · " + checked + " of " + pending.length + " products checked";
      await Promise.all(pending.slice(index, index + 2).map(async product => {
        try {
          await cdnLookup(product, false);
          if (product.images.length) found++;
        } catch {
          product.status = "Image lookup failed. Try searching this product again.";
        }
        checked++;
      }));
      if (checked % 10 === 0) render();
    }
    progress.textContent = found + " of " + checked + " products found images. " +
      (checked - found) + " still need images.";
    window.Runs?.add("Checked missing Vans images", { items: checked, started });
  } finally {
    busy--;
    render();
  }
}

if (searchMissing) searchMissing.onclick = searchMissingImages;
if (receiveListingBatch() && searchMissing) void searchMissingImages();

function saveImageWorkbook(workbook, file, activity, items) {
  if (window.HubExports) HubExports.workbook(XLSX, workbook, file, activity, { items });
  else XLSX.writeFile(workbook, file);
}
