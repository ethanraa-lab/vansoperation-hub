import {copyFile,cp,mkdir} from 'node:fs/promises';
await mkdir('../sorter-assets/_next',{recursive:true});
await cp('out/_next/static','../sorter-assets/_next/static',{recursive:true});
await copyFile('out/index.html','../collection-sorter.html');
