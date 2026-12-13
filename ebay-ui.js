/* History-selection eBay beta. API keys never enter the browser. */
(()=>{
 'use strict';
 const core=globalThis.InventoryEbay;
 if(!core)return;
 const button=document.createElement('button');button.type='button';button.className='primary';button.textContent='eBay export · Beta';button.hidden=true;
 historySelection.append(button);
 const style=document.createElement('style');style.textContent=`
 #ebayExportDialog{inset:0;margin:0;width:100%;max-width:none;height:100%;height:100dvh;max-height:none;border:0;border-radius:0;padding:max(20px,env(safe-area-inset-top)) 20px;background:#101820}
 .ebay-content{max-width:850px;margin:auto}.ebay-heading{display:flex;align-items:center;justify-content:space-between;gap:12px}.ebay-heading h2{margin:0}.ebay-content label{margin:12px 0}.ebay-content label input,.ebay-content label select,.ebay-content label textarea{margin-top:6px}
 .ebay-note{color:#a8becb;font-size:12px;line-height:1.6;white-space:pre-line}.ebay-status{white-space:pre-line;line-height:1.6;color:#ffda9f}.ebay-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:0 16px}.ebay-product{border-top:1px solid #344955;margin-top:20px;padding:20px 0}.ebay-product h3{margin:0 0 8px;overflow-wrap:anywhere}.ebay-product textarea{min-height:100px}.ebay-errors{padding-left:20px;color:#ffda9f;font-size:12px;line-height:1.6}.ebay-errors:empty{display:none}.ebay-required{color:#ffda9f}.ebay-actions{display:flex;flex-wrap:wrap;gap:12px;margin:20px 0}.ebay-download{display:block;color:#73efd4;overflow-wrap:anywhere;margin:16px 0}.ebay-product details,.ebay-shipping{margin:16px 0}.ebay-product summary,.ebay-shipping summary{cursor:pointer;padding:10px 0}.ebay-length{font-size:12px;color:#a8becb;text-align:right}.ebay-length.over-limit{color:#ffda9f}
 @media(max-width:480px){.ebay-grid{grid-template-columns:1fr}}`;
 document.head.append(style);
 const dialog=document.createElement('dialog');dialog.id='ebayExportDialog';dialog.setAttribute('aria-labelledby','ebayHeading');
 dialog.innerHTML=`<div class="ebay-content"><header class="ebay-heading"><h2 id="ebayHeading">eBay export · Beta</h2><button id="ebayClose" type="button">Close</button></header>
 <p class="ebay-note">Select saved products, generate eBay fields from their titles and descriptions, then review before downloading. This creates a workbook for upload; it does not post listings.</p>
 <label>AI provider<select id="ebayProvider"><option value="claude">Claude</option><option value="openai">OpenAI</option></select></label><p id="ebayProviderStatus" class="ebay-note"></p>
 <label>Original blank eBay category template (.xlsx)<input id="ebayTemplateInput" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></label><p id="ebayTemplateStatus" class="ebay-note">Choose the original blank template once. It stays in this browser.</p>
 <details class="ebay-shipping" open><summary>Shipping, returns, and listing defaults</summary><p class="ebay-note">AI does not set shipping or return policies. Load your successful export to copy settings that are consistent across its listings, or enter them here.</p>
 <label>Copy defaults from a previous eBay export (optional)<input id="ebayDefaultsInput" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></label>
 <label>Shipping setup<select id="ebayShippingMode"><option value="direct">Shipping and returns fields</option><option value="policies">eBay business policy names</option></select></label><div id="ebayDefaultsFields"></div><ul id="ebayDefaultsErrors" class="ebay-errors"></ul></details>
 <p id="ebayStatus" class="ebay-status" role="status" aria-live="polite"></p><div class="ebay-actions"><button id="ebayGenerate" type="button" class="primary">Generate eBay fields (AI)</button><button id="ebayDownload" type="button" disabled>Download eBay XLSX</button></div>
 <p class="ebay-note">Generate sends the selected titles, descriptions, vendor/type/tags, and saved condition to the selected AI provider using your API account. Generated suggestions are saved on this device and reused. Unknown required facts are highlighted for you to complete.</p>
 <div id="ebayDownloadLinks"></div><div id="ebayReview"></div></div>`;
 document.body.append(dialog);
 const el=id=>document.getElementById(id);
 let busy=false,opening=false,generation=0,book=null,catalog=null,templateInfo=null,providerStatus=null,products=[],drafts=new Map(),keys=new Map(),defaults=core.defaultSettings(),downloads=[],dbPromise,saveTimer,fieldId=0;
 function db(){
  if(!dbPromise)dbPromise=new Promise((resolve,reject)=>{const request=indexedDB.open('inventory-ebay-beta-v1',1);request.onupgradeneeded=()=>request.result.createObjectStore('records');request.onerror=()=>reject(request.error);request.onblocked=()=>reject(Error('Close older scanner tabs to open eBay storage.'));request.onsuccess=()=>{request.result.onversionchange=()=>{request.result.close();dbPromise=null;};resolve(request.result);};}).catch(error=>{dbPromise=null;throw error;});return dbPromise;
 }
 async function get(key){const database=await db();return new Promise((resolve,reject)=>{const transaction=database.transaction('records'),request=transaction.objectStore('records').get(key);request.onsuccess=()=>resolve(request.result);request.onerror=()=>reject(request.error);});}
 async function put(key,value){const database=await db();return new Promise((resolve,reject)=>{const transaction=database.transaction('records','readwrite');transaction.objectStore('records').put(value,key);transaction.oncomplete=()=>resolve();transaction.onerror=transaction.onabort=()=>reject(transaction.error||Error('Browser storage write failed.'));});}
 async function hash(input){const bytes=typeof input==='string'?new TextEncoder().encode(input):input;return [...new Uint8Array(await crypto.subtle.digest('SHA-256',bytes))].map(n=>n.toString(16).padStart(2,'0')).join('');}
 function status(text){el('ebayStatus').textContent=text;}
 function provider(){return el('ebayProvider').value;}
 async function post(action,payload={},timeout=180000){
  if(!state.url||!state.token)throw Error('Set your Apps Script URL and token in Settings first.');
  const url=new URL(state.url);if(url.protocol!=='https:')throw Error('The Apps Script URL must use HTTPS.');
  // Paid AI actions authenticate in the POST body; never add credentials to URLs.
  url.searchParams.delete('token');
  const abort=new AbortController(),timer=setTimeout(()=>abort.abort(),timeout);
  try{
   const response=await fetch(url,{method:'POST',body:JSON.stringify({token:state.token,mode:'shopify',action,...payload}),signal:abort.signal,redirect:'follow'});
   if(!response.ok)throw Error('eBay backend HTTP '+response.status);const data=await response.json();
   if(!data.ok){if(/unknown action/i.test(data.error||''))throw Error('Deploy the updated appscript.js and ebay-ai-appscript.js in the same Apps Script project, then reload.');throw Error(data.error||'eBay request failed.');}
   if(data.ebayApiVersion!==1)throw Error('Deploy the updated eBay Apps Script files before using this beta.');return data;
  }catch(error){if(error.name==='AbortError')throw Error('The AI request timed out. Wait a minute, then Generate again to recover a cached result.');throw error;}
  finally{clearTimeout(timer);}
 }
 const updateHistoryBeforeEbay=updateHistorySelection;
 updateHistorySelection=function(){updateHistoryBeforeEbay();button.hidden=state.mode!=='shopify'||!selectedHistorySkus.size;button.disabled=busy||opening||historyLoading||facebookExportBusy;if(busy||opening){el('selectAllHistory').disabled=true;el('exportFacebook').disabled=true;}};
 function updateButtons(){
  const configured=providerStatus?.providers.find(p=>p.id===provider())?.configured;
  el('ebayGenerate').disabled=busy||opening||!catalog||!configured||!products.length;
  el('ebayDownload').disabled=busy||opening||drafts.size!==products.length||!products.length||core.validateDefaults(defaults).length>0||products.some(p=>!drafts.has(p.sku)||core.issues(drafts.get(p.sku),catalog||[]).length>0);
  el('ebayClose').disabled=busy||opening;el('ebayProvider').disabled=busy||opening;el('ebayTemplateInput').disabled=busy||opening;el('ebayDefaultsInput').disabled=busy||opening;
  el('ebayGenerate').textContent=products.length&&drafts.size===products.length?'AI suggestions ready':'Generate eBay fields (AI)';
  el('ebayGenerate').disabled ||= !!products.length&&drafts.size===products.length;
  updateHistorySelection();
 }
 function showProvider(){const config=providerStatus?.providers.find(p=>p.id===provider());el('ebayProviderStatus').textContent=config?(config.configured?'Configured: '+config.model+'. AI runs only when you click Generate.':'Add '+(provider()==='claude'?'ANTHROPIC_API_KEY':'OPENAI_API_KEY')+' in Apps Script Project Settings > Script Properties. API keys are never saved in this page.'):'Checking server configuration…';}
 async function loadTemplate(record){
  const nextBook=await core.readWorkbook(record.bytes),nextCatalog=await core.catalogFromWorkbook(nextBook);
  book=nextBook;catalog=nextCatalog;templateInfo=record;el('ebayTemplateStatus').textContent=record.name+' · '+catalog.length+' categories · saved on this device';
 }
 async function restoreDrafts(){
  drafts=new Map();keys=new Map();el('ebayReview').replaceChildren();
  if(!catalog||!templateInfo||!providerStatus){updateButtons();return;}
  const model=providerStatus.providers.find(p=>p.id===provider())?.model||'';
  for(const product of products){
   const key='draft:'+await hash(JSON.stringify({version:1,endpoint:state.url,template:templateInfo.hash,provider:provider(),model,product}));keys.set(product.sku,key);
   const saved=await get(key);if(saved?.draft?.sku===product.sku&&saved.template===templateInfo.hash)drafts.set(product.sku,saved.draft);
  }
  renderReview();if(drafts.size)status('Restored '+drafts.size+' saved eBay draft(s). Review or generate the remaining products.');updateButtons();
 }
 async function saveDrafts(){for(const [sku,draft] of drafts){const key=keys.get(sku);if(key)await put(key,{template:templateInfo.hash,draft});}}
 function scheduleSave(){clearTimeout(saveTimer);saveTimer=setTimeout(()=>saveDrafts().catch(error=>status('Drafts remain on this page, but could not be saved: '+error.message)),250);}
 function listErrors(target,errors){target.replaceChildren();for(const error of errors){const li=document.createElement('li');li.textContent=error;target.append(li);}}
 function field(label,value,onInput,options={}){
  const wrapper=document.createElement('label');wrapper.textContent=label;
  let input;if(options.options){input=document.createElement('select');const blank=new Option('Select…','');input.add(blank);for(const option of options.options)input.add(new Option(option,option));if(value&&!options.options.includes(String(value)))input.add(new Option(String(value)+' · review',String(value)));}
  else{input=document.createElement(options.multiline?'textarea':'input');if(!options.multiline)input.type=options.type||'text';input.autocomplete='off';if(options.type==='number'){input.min=String(options.min??0);input.step=options.step||'any';}}
  input.value=String(value??'');input.addEventListener(options.options?'change':'input',()=>onInput(input.value));wrapper.append(input);return {wrapper,input};
 }
 function renderDefaults(){
  el('ebayShippingMode').value=defaults.mode;const container=el('ebayDefaultsFields');container.replaceChildren();const grid=document.createElement('div');grid.className='ebay-grid';
  const fields=defaults.mode==='policies'?['Location','Shipping profile name','Return profile name','Payment profile name','P:UPC','Best Offer Enabled']:['Location','Shipping service 1 option','Shipping service 1 cost','Max dispatch time','Returns accepted option','Returns within option','Return shipping cost paid by','P:UPC','Best Offer Enabled'];
  for(const name of fields){
   const options=name==='Returns accepted option'?{options:['ReturnsAccepted','ReturnsNotAccepted']}:name==='Returns within option'?{options:['Days_14','Days_30','Days_60']}:name==='Return shipping cost paid by'?{options:['Buyer','Seller']}:name==='Best Offer Enabled'?{options:['0','1']}:['Shipping service 1 cost','Max dispatch time'].includes(name)?{type:'number',step:name==='Max dispatch time'?'1':'0.01'}:{};
   const entry=field(name,defaults[name],value=>{defaults[name]=value;listErrors(el('ebayDefaultsErrors'),core.validateDefaults(defaults));updateButtons();void put('defaults',defaults).catch(error=>status(error.message));},options);grid.append(entry.wrapper);
  }
  const note=document.createElement('p');note.className='ebay-note';note.textContent='Listing format: FixedPrice · Duration: GTC. These defaults apply to every product in this export. Best Offer: 1 = enabled, 0 = disabled. Enter a product’s UPC below when available; otherwise the UPC default is used.';container.append(grid,note);listErrors(el('ebayDefaultsErrors'),core.validateDefaults(defaults));
 }
 function renderReview(){
  const container=el('ebayReview');container.replaceChildren();
  for(const product of products){
   const draft=drafts.get(product.sku),article=document.createElement('article');article.className='ebay-product';const heading=document.createElement('h3');heading.textContent=product.sku+' · '+(draft?.title||product.title);article.append(heading);
   if(!draft){const note=document.createElement('p');note.className='ebay-note';note.textContent='Waiting for AI suggestions.';article.append(note);container.append(article);continue;}
   const errors=document.createElement('ul');errors.className='ebay-errors';
   const refresh=()=>{listErrors(errors,core.issues(draft,catalog));updateButtons();scheduleSave();};
   const categorySelect=field('eBay category',draft.categoryId,value=>{draft.categoryId=value;const category=catalog.find(c=>c.id===value);if(!category?.conditions.includes(draft.conditionId))draft.conditionId='';renderReview();refresh();},{options:catalog.map(c=>c.id)});
   for(const option of categorySelect.input.options){const category=catalog.find(c=>c.id===option.value);if(category)option.textContent=category.path.split('/').filter(Boolean).slice(-2).join(' / ');}
   article.append(categorySelect.wrapper);
   const title=field('Title',draft.title,value=>{draft.title=value;length.textContent=Array.from(value).length+' / 80';length.classList.toggle('over-limit',Array.from(value).length>80);refresh();});const length=document.createElement('div');length.className='ebay-length';length.textContent=Array.from(draft.title).length+' / 80';length.classList.toggle('over-limit',Array.from(draft.title).length>80);article.append(title.wrapper,length);
   const category=catalog.find(c=>c.id===draft.categoryId),grid=document.createElement('div');grid.className='ebay-grid';
   grid.append(field('eBay condition',draft.conditionId,value=>{draft.conditionId=value;refresh();},{options:category?.conditions||[]}).wrapper,field('Price',draft.price,value=>{draft.price=value;refresh();},{type:'number',step:'0.01'}).wrapper,field('Quantity',draft.quantity,value=>{draft.quantity=value;refresh();},{type:'number',step:'1',min:1}).wrapper);
   grid.append(field('UPC (optional override)',draft.upc||'',value=>{draft.upc=value;refresh();}).wrapper);
   article.append(grid,field('Description',draft.description,value=>{draft.description=value;refresh();},{multiline:true}).wrapper);
   const required=document.createElement('div');required.className='ebay-grid';const extra=document.createElement('details'),summary=document.createElement('summary');summary.textContent='Additional item specifics';extra.append(summary);const extraGrid=document.createElement('div');extraGrid.className='ebay-grid';extra.append(extraGrid);
   for(const specific of category?.fields||[]){
    const available=core.optionsFor(specific,draft.aspects),value=draft.aspects[specific.name]||'';
    const entry=field(specific.name.replace(/^C:/,'')+(specific.required?' · Required':specific.recommended?' · Recommended':''),value,next=>{
     draft.aspects[specific.name]=next;
     if(category.fields.some(f=>f.dependsOn?.field===specific.name)){for(const dependent of category.fields.filter(f=>f.dependsOn?.field===specific.name))if(!core.optionsFor(dependent,draft.aspects).includes(draft.aspects[dependent.name]))draft.aspects[dependent.name]='';renderReview();}
     refresh();
    },specific.allowCustom?{}:{options:available});
    if(specific.required)entry.wrapper.classList.add('ebay-required');
    if(specific.allowCustom&&available.length){
     const datalist=document.createElement('datalist');datalist.id='ebay-options-'+(++fieldId);entry.input.setAttribute('list',datalist.id);
     const populate=()=>{datalist.replaceChildren();const query=entry.input.value.toLowerCase();for(const option of available.filter(v=>!query||v.toLowerCase().includes(query)).slice(0,60)){const node=document.createElement('option');node.value=option;datalist.append(node);}};
     populate();entry.input.addEventListener('input',populate);entry.wrapper.append(datalist);
    }
    (specific.required?required:extraGrid).append(entry.wrapper);
   }
   article.append(required);if(extraGrid.childElementCount)article.append(extra);
   const photoNote=document.createElement('p');photoNote.className='ebay-note';photoNote.textContent=draft.images.length+' saved photo(s)'+(draft.images.length>12?' · only the first 12 will be exported':'')+(draft.lastExportedAt?' · previously exported '+new Date(draft.lastExportedAt).toLocaleString():'');article.append(photoNote);
   if(draft.notes?.length){const notes=document.createElement('p');notes.className='ebay-note';notes.textContent='AI notes: '+draft.notes.join(' ');article.append(notes);}
   listErrors(errors,core.issues(draft,catalog));article.append(errors);container.append(article);
  }
 }
 async function open(){
  if(busy||opening||!selectedHistorySkus.size)return;opening=true;generation++;const thisGeneration=generation,skus=[...selectedHistorySkus];products=[];drafts.clear();el('ebayReview').replaceChildren();dialog.showModal();status('Loading selected products…');updateButtons();
  try{
   if(!navigator.onLine)throw Error('Connect to prepare the latest saved products.');
   if(skus.length>100)throw Error('Select at most 100 products for this beta.');
   await refreshPhotoStore();if(uploadPhotos.some(photo=>skus.includes(String(photo.sku)))||skus.some(sku=>state.products[sku]?.dirty))throw Error('Finish saving and uploading the selected products first.');
   await syncQueue();if(syncing||state.queue.length)throw Error('Finish syncing pending changes before exporting.');
   providerStatus=await post('ebayStatus',{},30000);products=(await post('ebaySnapshot',{skus},30000)).products;
   if(thisGeneration!==generation)return;
   el('ebayProvider').value=state.ebayProvider||'claude';if(!['claude','openai'].includes(el('ebayProvider').value))el('ebayProvider').value='claude';showProvider();
   defaults=(await get('defaults'))||core.defaultSettings();renderDefaults();
   const saved=await get('template');if(saved&&(!templateInfo||saved.hash!==templateInfo.hash))await loadTemplate(saved);
   await restoreDrafts();if(!drafts.size)status('Choose a template if needed, then Generate eBay fields. Review shipping and returns before downloading.');
  }catch(error){status(error.message);}
  finally{opening=false;updateButtons();}
 }
 button.onclick=open;
 el('ebayClose').onclick=()=>dialog.close();dialog.addEventListener('cancel',event=>{if(busy||opening)event.preventDefault();});
 el('ebayProvider').onchange=async()=>{state.ebayProvider=provider();persist();showProvider();opening=true;updateButtons();try{await restoreDrafts();}catch(error){status(error.message);}finally{opening=false;updateButtons();}};
 el('ebayTemplateInput').onchange=async()=>{
  const file=el('ebayTemplateInput').files[0];if(!file)return;opening=true;updateButtons();status('Reading eBay template…');
  try{if(file.size>10*1024*1024)throw Error('Choose a template smaller than 10 MB.');const bytes=await file.arrayBuffer(),record={name:file.name,bytes,hash:await hash(bytes)};await loadTemplate(record);await put('template',record);await restoreDrafts();status('Template ready. Generate eBay fields when you are ready.');}catch(error){status(error.message);}finally{opening=false;updateButtons();el('ebayTemplateInput').value='';}
 };
 el('ebayDefaultsInput').onchange=async()=>{
  const file=el('ebayDefaultsInput').files[0];if(!file)return;opening=true;updateButtons();
  try{if(file.size>10*1024*1024)throw Error('Choose a workbook smaller than 10 MB.');const previous=await core.readWorkbook(await file.arrayBuffer()),previousCatalog=await core.catalogFromWorkbook(previous,{allowPopulated:true}),result=await core.defaultsFromWorkbook(previous,previousCatalog);defaults=result.defaults;await put('defaults',defaults);renderDefaults();status('Copied shared defaults from '+result.records+' listings.'+(result.different.length?' These varied and need review: '+result.different.join(', '):''));}catch(error){status(error.message);}finally{opening=false;updateButtons();el('ebayDefaultsInput').value='';}
 };
 el('ebayShippingMode').onchange=()=>{defaults.mode=el('ebayShippingMode').value;renderDefaults();updateButtons();void put('defaults',defaults).catch(error=>status(error.message));};
 el('ebayGenerate').onclick=async()=>{
  if(busy||opening||!catalog)return;busy=true;updateButtons();
  try{
   const pending=products.filter(p=>!drafts.has(p.sku));
   if(pending.some(p=>!p.title||!p.images.length||p.images.some(url=>{try{return new URL(url).protocol!=='https:';}catch{return true;}})))throw Error('Selected products need titles and uploaded public HTTPS photos before AI generation.');
   const batchSize=providerStatus.batchLimit||5;
   for(let offset=0;offset<pending.length;offset+=batchSize){
    const batch=pending.slice(offset,offset+batchSize);status('Generating eBay fields · '+drafts.size+' of '+products.length+' products ready…');
    const data=await post('ebayInfer',{provider:provider(),skus:batch.map(p=>p.sku),catalog:core.promptCatalog(catalog,batch)});
    for(const source of data.products){const inference=data.inferences.find(item=>item.sku===source.sku);if(!inference)throw Error('AI did not return '+source.sku);const expected=products.find(p=>p.sku===source.sku);if(JSON.stringify(source)!==JSON.stringify(expected))throw Error('Product '+source.sku+' changed while preparing. Close and reopen eBay export to refresh it.');drafts.set(source.sku,core.normalizeDraft(source,inference,catalog));}
    await saveDrafts();renderReview();
   }
   status('AI suggestions are ready. Review category, condition, required specifics, shipping, and returns. Missing facts stay highlighted.');
  }catch(error){status(error.message+'\nCompleted suggestions are retained. Generate again to continue remaining products.');}
  finally{busy=false;renderReview();updateButtons();}
 };
 el('ebayDownload').onclick=async()=>{
  if(busy||opening||!book)return;busy=true;updateButtons();
  try{
   const selected=products.map(p=>drafts.get(p.sku));if(selected.some(d=>!d))throw Error('Generate the remaining products first.');
   const bytes=await core.exportWorkbook(book,catalog,selected,defaults);await saveDrafts();await put('defaults',defaults);
   const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));downloads.push(url);const link=document.createElement('a');link.className='ebay-download';link.href=url;link.download='ebay-listings-'+new Date().toISOString().replace(/[:.]/g,'-')+'.xlsx';link.textContent='Download '+link.download;el('ebayDownloadLinks').append(link);link.click();
   for(const draft of selected)draft.lastExportedAt=new Date().toISOString();await saveDrafts();status('Workbook downloaded for '+selected.length+' products. Upload it to eBay and check eBay’s results report. This app has not published any listings.');
  }catch(error){status(error.message);}finally{busy=false;updateButtons();}
 };
 window.addEventListener('pagehide',event=>{if(!event.persisted)downloads.forEach(url=>URL.revokeObjectURL(url));});
 updateHistorySelection();
})();
