/* eBay workbook reader/writer. Templates stay on this device; no spreadsheet library/CDN. */
(function(root){
 'use strict';
 const decoder=new TextDecoder(),encoder=new TextEncoder();
 const MAX_FILE=10*1024*1024,MAX_EXPANDED=64*1024*1024;
 function decode(value){return String(value).replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi,(_,entity)=>entity[0]==='#'?String.fromCodePoint(entity[1].toLowerCase()==='x'?parseInt(entity.slice(2),16):parseInt(entity.slice(1),10)):({amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"}[entity.toLowerCase()]));}
 function attributes(xml){const result=Object.create(null);for(const m of xml.matchAll(/([\w:.-]+)="([^"]*)"/g))result[m[1]]=decode(m[2]);return result;}
 function runs(xml){return [...xml.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map(m=>decode(m[1])).join('');}
 function columnNumber(value){let n=0;for(const c of value)n=n*26+c.charCodeAt(0)-64;return n;}
 function column(address){return address.replace(/\d+$/,'');}
 function rowNumber(address){return Number(address.match(/\d+$/)?.[0]);}
 function xml(value){return String(value??'').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');}
 const crcTable=Array.from({length:256},(_,n)=>{for(let i=0;i<8;i++)n=n&1?0xedb88320^(n>>>1):n>>>1;return n>>>0;});
 function crc32(bytes){let crc=0xffffffff;for(const byte of bytes)crc=crcTable[(crc^byte)&255]^(crc>>>8);return (crc^0xffffffff)>>>0;}
 function zipEntries(input){
  const bytes=input instanceof Uint8Array?input:new Uint8Array(input),view=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  if(bytes.length>MAX_FILE||bytes.length<22)throw Error('Choose an eBay XLSX template smaller than 10 MB.');
  let end=-1;for(let i=bytes.length-22;i>=Math.max(0,bytes.length-65557);i--)if(view.getUint32(i,true)===0x06054b50&&i+22+view.getUint16(i+20,true)===bytes.length){end=i;break;}
  if(end<0)throw Error('This file is not a supported XLSX workbook.');
  if(view.getUint16(end+4,true)||view.getUint16(end+6,true))throw Error('Split ZIP files are unsupported.');
  const count=view.getUint16(end+10,true);let offset=view.getUint32(end+16,true),expanded=0;const entries=new Map();
  if(count>2000||count===65535)throw Error('This workbook is too complex for this beta.');
  for(let i=0;i<count;i++){
   if(offset+46>bytes.length||view.getUint32(offset,true)!==0x02014b50)throw Error('Invalid workbook directory.');
   const flags=view.getUint16(offset+8,true),method=view.getUint16(offset+10,true),size=view.getUint32(offset+24,true),compressed=view.getUint32(offset+20,true),nameSize=view.getUint16(offset+28,true),extra=view.getUint16(offset+30,true),comment=view.getUint16(offset+32,true),local=view.getUint32(offset+42,true);
   const name=decoder.decode(bytes.subarray(offset+46,offset+46+nameSize));expanded+=size;
   if(flags&1||![0,8].includes(method)||expanded>MAX_EXPANDED||local+30>bytes.length||name.split('/').includes('..')||entries.has(name))throw Error('Encrypted, oversized, or invalid workbook.');
   if(view.getUint32(local,true)!==0x04034b50)throw Error('Invalid workbook entry.');
   const start=local+30+view.getUint16(local+26,true)+view.getUint16(local+28,true);
   if(start+compressed>bytes.length)throw Error('Incomplete workbook entry.');
   entries.set(name,{name,method,size,crc:view.getUint32(offset+16,true),time:view.getUint16(offset+12,true),date:view.getUint16(offset+14,true),data:bytes.slice(start,start+compressed)});
   offset+=46+nameSize+extra+comment;
  }
  if([...entries.keys()].some(name=>/vbaProject\.bin$/i.test(name)))throw Error('Use an XLSX template without macros.');
  return entries;
 }
 async function entryText(entry){
  if(!entry)throw Error('A required workbook part is missing.');
  let bytes=entry.data;
  if(entry.method===8){
   let decompressor;try{decompressor=new DecompressionStream('deflate-raw');}catch{throw Error('Update your browser to import Excel templates. Raw ZIP decompression is unavailable.');}
   const reader=new Blob([bytes]).stream().pipeThrough(decompressor).getReader(),chunks=[];let length=0;
   try{while(true){const part=await reader.read();if(part.done)break;length+=part.value.length;if(length>entry.size||length>MAX_EXPANDED)throw Error('Workbook entry exceeds its declared size.');chunks.push(part.value);}}
   catch(error){await reader.cancel().catch(()=>{});throw error;}
   bytes=new Uint8Array(length);let at=0;for(const part of chunks){bytes.set(part,at);at+=part.length;}
  }
  if(bytes.length!==entry.size||crc32(bytes)!==entry.crc)throw Error('Workbook checksum failed. Choose the original download again.');
  const text=decoder.decode(bytes);if(/<!DOCTYPE|<!ENTITY/i.test(text))throw Error('Unsupported XML declarations in workbook.');return text;
 }
 function cellsFromXml(source,shared){
  const cells=new Map();for(const m of source.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)){
   const a=attributes(m[1]),body=m[2]||'',raw=body.match(/<v\b[^>]*>([\s\S]*?)<\/v>/)?.[1];let value=null;
   if(a.t==='s')value=raw===undefined?null:shared[Number(raw)];else if(a.t==='inlineStr')value=runs(body);else if(a.t==='b')value=raw==='1';else if(['str','e','d'].includes(a.t))value=raw===undefined?null:decode(raw);else if(raw!==undefined)value=Number(raw);
   if(a.r)cells.set(a.r,{value,style:a.s,formula:body.match(/<f\b[^>]*>([\s\S]*?)<\/f>/)?.[1]});
  }return cells;
 }
 async function readWorkbook(input){
  const entries=zipEntries(input),parts=new Map();
  async function text(name){if(!parts.has(name))parts.set(name,await entryText(entries.get(name)));return parts.get(name);}
  const workbook=await text('xl/workbook.xml'),rels=await text('xl/_rels/workbook.xml.rels');
  const relationships=new Map([...rels.matchAll(/<Relationship\b([^>]*)\/?\s*>/g)].map(m=>{const a=attributes(m[1]);return [a.Id,a.Target];}));
  const shared=entries.has('xl/sharedStrings.xml')?[...(await text('xl/sharedStrings.xml')).matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)].map(m=>runs(m[1])):[];
  const names=new Map([...workbook.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)].map(m=>[attributes(m[1]).name,decode(m[2])]));
  const sheets=[];
  for(const m of workbook.matchAll(/<sheet\b([^>]*)\/?\s*>/g)){
   const meta=attributes(m[1]),target=relationships.get(meta['r:id']);if(!target||target.includes('..'))throw Error('Unsupported worksheet location.');
   sheets.push({name:meta.name,part:target.startsWith('/')?target.slice(1):'xl/'+target,state:meta.state||'visible'});
  }
  async function sheet(name){const meta=sheets.find(s=>s.name===name);if(!meta)throw Error('Template is missing '+name+'. Use a smart category template from eBay.');if(!meta.cells){meta.source=await text(meta.part);meta.cells=cellsFromXml(meta.source,shared);}return meta;}
  return {entries,parts,names,sheets,sheet};
 }
 function rowValues(sheet,row){return [...sheet.cells].filter(([address,cell])=>rowNumber(address)===row&&cell.value!==null&&cell.value!=='').map(([address,cell])=>({column:column(address),value:cell.value})).sort((a,b)=>columnNumber(a.column)-columnNumber(b.column));}
 function namedValues(book,aspects,name){
  const formula=book.names.get(name),m=formula?.match(/^'?Aspects'?!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/);
  if(!m||m[2]!==m[4])return [];
  return rowValues(aspects,Number(m[2])).filter(c=>columnNumber(c.column)>=columnNumber(m[1])&&columnNumber(c.column)<=columnNumber(m[3])).map(c=>String(c.value));
 }
 async function catalogFromWorkbook(book,{allowPopulated=false}={}){
  const categories=await book.sheet('Categories'),aspects=await book.sheet('Aspects'),metaRows=new Map(),dependencyKeys=new Map();
  for(const [address,cell] of aspects.cells){const row=rowNumber(address);if(!metaRows.has(row))metaRows.set(row,new Map());metaRows.get(row).set(column(address),cell.value);}
  for(const row of metaRows.values())if(String(row.get('A')||'').includes('|'))dependencyKeys.set(String(row.get('A')),String(row.get('B')));
  const result=[];
  for(const meta of book.sheets.filter(s=>s.name.startsWith('Cat-'))){
   const sheet=await book.sheet(meta.name),headers=rowValues(sheet,4).map(c=>({column:c.column,name:String(c.value)}));
   if(!headers.some(h=>/^\*Action\(SiteID=US\|Country=US\|Currency=USD\|/.test(h.name)))throw Error('This beta supports the US/USD smart category template.');
   const categoryId=sheet.cells.get('C5')?.formula?.match(/,"(\d+)",/)?.[1]||String(sheet.cells.get('C5')?.value||'');
   const categoryRow=[...categories.cells].find(([address,cell])=>column(address)==='B'&&String(cell.value)===categoryId);
   if(!categoryRow)throw Error('Cannot resolve category for '+meta.name+'.');
   const categoryPath=String(categories.cells.get('A'+rowNumber(categoryRow[0]))?.value||meta.name),conditionOptions=rowValues(categories,rowNumber(categoryRow[0])).filter(c=>columnNumber(c.column)>=3).map(c=>String(c.value));
   const titleColumn=headers.find(h=>h.name==='Title')?.column;
   if(!allowPopulated&&[...sheet.cells].some(([address,cell])=>column(address)===titleColumn&&rowNumber(address)>=5&&cell.value))throw Error('Choose the blank eBay category template. This workbook already contains listings.');
   const validations=[...sheet.source.matchAll(/<dataValidation\b([^>]*)>([\s\S]*?)<\/dataValidation>/g)].map(m=>({...attributes(m[1]),formula:decode(m[2].match(/<formula1[^>]*>([\s\S]*?)<\/formula1>/)?.[1]||'')}));
   const fields=headers.filter(h=>h.name.startsWith('C:')).map(header=>{
    const source=[...metaRows.values()].find(row=>String(row.get('A'))===categoryId&&row.get('B')===header.name);
    const validation=validations.find(v=>v.sqref?.split(/\s+/).some(range=>range.startsWith(header.column+'5:')));
    const base='_'+categoryId+'_'+String(source?.get('C')||''),field={...header,required:source?.get('E')==='REQUIRED',recommended:source?.get('E')==='PREFERRED',allowCustom:!['true','1'].includes(validation?.showErrorMessage),options:namedValues(book,aspects,base)};
    if(header.name==='C:Size'&&headers.some(h=>h.name==='C:Size Type')){
     const options=Object.create(null);
     for(const [key,suffix] of dependencyKeys){if(!key.startsWith(categoryId+'|CSize|'))continue;options[key.split('|')[2]]=namedValues(book,aspects,base+'_'+suffix);}
     if(Object.keys(options).length)field.dependsOn={field:'C:Size Type',options};
    }
    return field;
   });
   result.push({id:categoryId,name:meta.name.replace(/^Cat-/,''),path:categoryPath,sheet:meta.name,part:meta.part,headers,conditions:conditionOptions,fields});
  }
  if(!result.length||result.length>10)throw Error('Choose an eBay smart template containing 1–10 categories.');
  return result;
 }
 function optionsFor(field,aspects){if(field.dependsOn)return field.dependsOn.options[aspects[field.dependsOn.field]]||[];return field.options||[];}
 function promptCatalog(catalog,products){
  const words=new Set(products.flatMap(p=>(String(p.title)+' '+String(p.description||'')).toLowerCase().match(/[\p{L}\p{N}]+/gu)||[]));
  return catalog.map(c=>({id:c.id,name:c.path,conditions:c.conditions,fields:c.fields.map(f=>{
   let options=f.options;
   if(f.allowCustom){const matches=options.filter(option=>String(option).toLowerCase().split(/\W+/).some(word=>word.length>2&&words.has(word)));options=[...new Set([...matches.slice(0,35),...options.slice(0,15)])];}
   if(f.dependsOn)options=[];
   return {name:f.name,required:f.required,allowCustom:f.allowCustom,options:options.slice(0,500),dependsOn:f.dependsOn||null};
  })}));
 }
 function normalizeDraft(source,inference,catalog){
  const category=catalog.find(c=>c.id===String(inference?.categoryId)),aspects=Object.create(null);
  for(const pair of inference?.aspects||[]){const field=category?.fields.find(f=>f.name===pair.name);if(field&&typeof pair.value==='string')aspects[pair.name]=pair.value.trim();}
  for(const field of category?.fields||[]){const current=aspects[field.name];if(!current)continue;const exact=optionsFor(field,aspects).find(option=>option.toLowerCase()===current.toLowerCase());if(exact)aspects[field.name]=exact;}
  const condition=category?.conditions.find(value=>value===inference?.conditionId||value.split('-')[0]===inference?.conditionId)||'';
  return {sku:source.sku,title:source.title,description:source.description||String(inference?.description||''),price:String(source.price??''),quantity:String(source.quantity??'1'),upc:'',images:[...source.images],categoryId:category?.id||'',conditionId:condition,aspects,notes:(inference?.notes||[]).filter(n=>typeof n==='string').slice(0,10)};
 }
 const DEFAULT_FIELDS=['Format','Duration','P:UPC','Best Offer Enabled','Location','Shipping service 1 option','Shipping service 1 cost','Shipping service 1 priority','Max dispatch time','Returns accepted option','Returns within option','Refund option','Return shipping cost paid by','Shipping profile name','Return profile name','Payment profile name'];
 function defaultSettings(){return {mode:'direct',Format:'FixedPrice',Duration:'GTC','P:UPC':'Does not apply','Best Offer Enabled':'1',Location:'','Shipping service 1 option':'','Shipping service 1 cost':'','Shipping service 1 priority':'1','Max dispatch time':'3','Returns accepted option':'ReturnsAccepted','Returns within option':'Days_14','Refund option':'MoneyBack','Return shipping cost paid by':'Buyer','Shipping profile name':'','Return profile name':'','Payment profile name':''};}
 async function defaultsFromWorkbook(book,catalog){
  const records=[];
  for(const category of catalog){const sheet=await book.sheet(category.sheet),titleColumn=category.headers.find(h=>h.name==='Title').column;
   const rows=[...sheet.cells].filter(([a,c])=>column(a)===titleColumn&&rowNumber(a)>=5&&c.value).map(([a])=>rowNumber(a));
   for(const row of rows){const record={};for(const field of DEFAULT_FIELDS){const header=category.headers.find(h=>h.name===field);record[field]=header?String(sheet.cells.get(header.column+row)?.value??''):'';}records.push(record);}
  }
  if(!records.length)throw Error('This workbook has no populated listings to copy defaults from.');
  const defaults=defaultSettings(),different=[];
  for(const field of DEFAULT_FIELDS){const values=[...new Set(records.map(r=>r[field]))];if(values.length===1)defaults[field]=values[0];else{defaults[field]='';different.push(field);}}
  defaults.mode=['Shipping profile name','Return profile name','Payment profile name'].every(k=>defaults[k])?'policies':'direct';
  return {defaults,different,records:records.length};
 }
 function validateDefaults(defaults){
  const errors=[];if(!String(defaults.Location||'').trim())errors.push('Enter the item location.');
  if(defaults.Format!=='FixedPrice'||defaults.Duration!=='GTC')errors.push('The beta supports FixedPrice / GTC listings.');
  if(defaults.mode==='policies'){for(const key of ['Shipping profile name','Return profile name','Payment profile name'])if(!String(defaults[key]||'').trim())errors.push('Enter '+key+'.');}
  else{
   if(!String(defaults['Shipping service 1 option']||'').trim())errors.push('Enter a shipping service code or load defaults from your successful export.');
   const cost=String(defaults['Shipping service 1 cost']??'').trim(),dispatch=String(defaults['Max dispatch time']??'').trim();
   if(!cost||!Number.isFinite(Number(cost))||Number(cost)<0)errors.push('Enter a valid shipping cost (zero is allowed).');
   if(!dispatch||!Number.isInteger(Number(dispatch))||Number(dispatch)<0||Number(dispatch)>30)errors.push('Enter a valid dispatch time.');
   if(!['ReturnsAccepted','ReturnsNotAccepted'].includes(defaults['Returns accepted option']))errors.push('Choose a return policy.');
   if(defaults['Returns accepted option']==='ReturnsAccepted'&&(!['Days_14','Days_30','Days_60'].includes(defaults['Returns within option'])||!['Buyer','Seller'].includes(defaults['Return shipping cost paid by'])))errors.push('Complete the return period and payer.');
  }return errors;
 }
 function issues(draft,catalog){
  const errors=[],category=catalog.find(c=>c.id===draft.categoryId);
  if(!draft.sku||!String(draft.title).trim())errors.push('SKU and title are required.');
  if(Array.from(String(draft.title)).length>80)errors.push('Shorten the title to 80 characters.');
  if(!String(draft.description||'').trim())errors.push('Enter a description.');
  if(String(draft.price).trim()===''||!Number.isFinite(Number(draft.price))||Number(draft.price)<0)errors.push('Enter a valid price.');
  if(!/^\d+$/.test(String(draft.quantity))||Number(draft.quantity)<1)errors.push('Quantity must be a positive whole number.');
  if(!draft.images.length||draft.images.some(value=>{try{const url=new URL(value);return url.protocol!=='https:'||!!url.username||!!url.password;}catch{return true;}}))errors.push('Finish uploading photos and use public HTTPS image URLs.');
  if(!category){errors.push('Choose a supported category.');return errors;}
  if(!category.conditions.includes(draft.conditionId))errors.push('Choose the eBay condition, including tag status or wear.');
  for(const field of category.fields){const value=String(draft.aspects[field.name]||'').trim();if(field.required&&!value)errors.push(field.name+' is required.');else if(value&&!field.allowCustom&&!optionsFor(field,draft.aspects).includes(value))errors.push(field.name+' must match an allowed option for this size type/category.');}
  return errors;
 }
 function listingValues(draft,category,defaults){
  const values=Object.create(null);for(const h of category.headers)values[h.name]='';
  const action=category.headers.find(h=>h.name.startsWith('*Action')).name;
  Object.assign(values,{[action]:'Add','Custom Label (SKU)':draft.sku,'Category ID':category.id,'Category Name':category.path,Title:draft.title,'Start price':Number(draft.price),Quantity:Number(draft.quantity),'Item photo URL':draft.images.slice(0,12).join('|'),'Condition ID':draft.conditionId,Description:draft.description,Format:'FixedPrice',Duration:'GTC'});
  values.Location=String(defaults.Location).trim();
  values['P:UPC']=String(draft.upc||defaults['P:UPC']||'');values['Best Offer Enabled']=String(defaults['Best Offer Enabled']??'');
  const keys=defaults.mode==='policies'?['Shipping profile name','Return profile name','Payment profile name']:['Shipping service 1 option','Shipping service 1 cost','Shipping service 1 priority','Max dispatch time','Returns accepted option','Returns within option','Refund option','Return shipping cost paid by'];
  for(const key of keys){if(defaults['Returns accepted option']==='ReturnsNotAccepted'&&['Returns within option','Refund option','Return shipping cost paid by'].includes(key))continue;values[key]=defaults[key]??'';}
  for(const field of category.fields)values[field.name]=draft.aspects[field.name]||'';
  return values;
 }
 function patchRows(sheetSource,category,drafts,defaults){
  const sheetData=sheetSource.match(/<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/);if(!sheetData)throw Error('Worksheet rows are missing.');
  const rows=new Map([...sheetData[1].matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)].map(m=>[Number(attributes(m[1]).r),m[0]]));
  for(let i=0;i<drafts.length;i++){
   const n=i+5,values=listingValues(drafts[i],category,defaults);
   const cells=category.headers.filter(h=>values[h.name]!==''&&values[h.name]!==undefined).map(h=>{const value=values[h.name],address=h.column+n;return typeof value==='number'?'<c r="'+address+'"><v>'+value+'</v></c>':'<c r="'+address+'" t="inlineStr"><is><t xml:space="preserve">'+xml(value)+'</t></is></c>';}).join('');
   rows.set(n,'<row r="'+n+'">'+cells+'</row>');
  }
  return sheetSource.replace(sheetData[0],()=>'<sheetData>'+[...rows].sort((a,b)=>a[0]-b[0]).map(([,value])=>value).join('')+'</sheetData>');
 }
 function writeZip(entries,changes){
  const chunks=[],central=[];let offset=0,centralSize=0;
  for(const original of entries.values()){
   const changed=changes.get(original.name),entry=changed?{...original,method:0,size:changed.length,crc:crc32(changed),data:changed}:original;
   const name=encoder.encode(entry.name),local=new Uint8Array(30),directory=new Uint8Array(46),l=new DataView(local.buffer),d=new DataView(directory.buffer);
   l.setUint32(0,0x04034b50,true);l.setUint16(4,20,true);l.setUint16(6,0x800,true);l.setUint16(8,entry.method,true);l.setUint16(10,entry.time,true);l.setUint16(12,entry.date,true);l.setUint32(14,entry.crc,true);l.setUint32(18,entry.data.length,true);l.setUint32(22,entry.size,true);l.setUint16(26,name.length,true);
   d.setUint32(0,0x02014b50,true);d.setUint16(4,20,true);d.setUint16(6,20,true);d.setUint16(8,0x800,true);d.setUint16(10,entry.method,true);d.setUint16(12,entry.time,true);d.setUint16(14,entry.date,true);d.setUint32(16,entry.crc,true);d.setUint32(20,entry.data.length,true);d.setUint32(24,entry.size,true);d.setUint16(28,name.length,true);d.setUint32(42,offset,true);
   chunks.push(local,name,entry.data);central.push(directory,name);offset+=30+name.length+entry.data.length;centralSize+=46+name.length;
  }
  const end=new Uint8Array(22),view=new DataView(end.buffer);view.setUint32(0,0x06054b50,true);view.setUint16(8,entries.size,true);view.setUint16(10,entries.size,true);view.setUint32(12,centralSize,true);view.setUint32(16,offset,true);
  const result=new Uint8Array(offset+centralSize+22);let at=0;for(const chunk of [...chunks,...central,end]){result.set(chunk,at);at+=chunk.length;}return result;
 }
 async function exportWorkbook(book,catalog,drafts,defaults){
  const errors=validateDefaults(defaults);for(const draft of drafts)errors.push(...issues(draft,catalog).map(e=>draft.sku+': '+e));
  if(!drafts.length)errors.push('Select products to export.');if(errors.length)throw Error(errors.join('\n'));
  const changes=new Map();
  for(const category of catalog){const selected=drafts.filter(d=>d.categoryId===category.id);if(!selected.length)continue;if(selected.length>996)throw Error('Export at most 996 products per category.');const sheet=await book.sheet(category.sheet);changes.set(category.part,encoder.encode(patchRows(sheet.source,category,selected,defaults)));}
  return writeZip(book.entries,changes);
 }
 root.InventoryEbay={readWorkbook,catalogFromWorkbook,promptCatalog,normalizeDraft,optionsFor,defaultSettings,defaultsFromWorkbook,validateDefaults,issues,exportWorkbook,listingValues,crc32};
})(globalThis);
