'use strict';
const SHARE_URL='https://1drv.ms/x/c/2ee73f297841586a/IQCAxU-F7r4PSaNLDdXa-Pt1Acf-OroehwyfQ7l7G75oz5U?e=bbBYsF';
const REDIRECT_URI='https://khsb14.github.io/resale-dashboard/';
const SCOPES=['Files.ReadWrite'];
let auth,account,workbook,sheetName,drivePath,version,dirty=false,busy=false,ready=false;
const shareId='u!'+btoa(SHARE_URL).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');
function notice(s,tone='info'){$('notice').textContent=s;const status=$('saveStatus');if(status){status.textContent=s;status.dataset.tone=tone;}}
function gate(title,message){$('accessTitle').textContent=title;$('accessMessage').textContent=message;$('access').hidden=false;}
function clearData(){items=[];workbook=null;version=null;ready=false;dirty=false;$('dashboard').hidden=true;$('rows').replaceChildren();$('stats').replaceChildren();$('modal').close();$('offersModal').close();}
function setBusy(v){busy=v;document.querySelectorAll('#dashboard button,#dashboard input,#dashboard select,#form button,#form input,#form select,#form textarea,#offersForm button,#offersForm input,#offersForm textarea,#signout,#signin').forEach(e=>e.disabled=v);$('dashboard').setAttribute('aria-busy',String(v));}
async function token(){
 if(!account)throw Error('Please sign in again.');
 try{return (await auth.acquireTokenSilent({scopes:SCOPES,account})).accessToken;}
 catch(e){if(e instanceof msal.InteractionRequiredAuthError)throw Error('Your sign-in needs attention. Sign out, then sign in again.');throw e;}
}
async function graph(path,options={},stage='Microsoft request'){
 const response=await fetch('https://graph.microsoft.com/v1.0'+path,{...options,cache:'no-store',headers:{Authorization:'Bearer '+await token(),...options.headers}});
 if(!response.ok){let detail={};try{detail=await response.json();}catch(e){}const err=Error('Microsoft request failed');err.status=response.status;err.code=detail.error?.code||'unknownError';err.stage=stage;throw err;}
 return response.json();
}
function explain(error,writing=false){
 if(writing){notice('NOT SAVED — '+(error.message||'The OneDrive save could not be confirmed.')+(error.status?'\n'+(error.stage||'Microsoft request')+': HTTP '+error.status+' ('+(error.code||'unknownError')+').':'')+'\nYour edits are still on this page. Export an Excel copy before closing or refreshing.','error');return;}
 const diagnostic=error.status?' Details: '+(error.stage||'Microsoft request')+' — HTTP '+error.status+' ('+(error.code||'unknownError')+').':'';
 if(error.status===401){clearData();gate('Please sign in again','Microsoft did not accept your current sign-in. Sign out and sign in again.'+diagnostic);return;}
 if(error.status===404){clearData();gate('Unable to find the shared spreadsheet','The link may have changed, or Microsoft may be hiding a file your account cannot access.'+diagnostic);return;}
 if(error.status===403){
  if(writing&&error.status===403){notice('You do not have permission to save to this spreadsheet. Your edits have not been uploaded. Ask the owner for editing access.');return;}
  clearData();gate('You do not have access to the data','Microsoft denied the dashboard request. If you can open the spreadsheet in Excel, send the details below to the dashboard owner so the app connection can be checked.'+diagnostic);return;
 }
 if(error.status===412||error.status===409){notice('The spreadsheet changed or is busy. Your edits have not been saved. Export an Excel copy of your edits, then refresh before trying again.');return;}
 const msg=error.status===423?'The spreadsheet is locked. Close it in Excel and try again.':error.status===429?'Microsoft is receiving too many requests. Please wait a moment and try again.':error.status?'Microsoft returned error '+error.status+'. Please try again.':error.message||'The connection failed. Please try again.';
 if(ready)notice(msg+(writing?' Saving was not confirmed. Check Excel before retrying; your edits remain here.':''));
 else gate('Unable to load the spreadsheet',msg);
}

const OFFER_HEADERS=['Item ID','Item','Offer amount','Buyer','Notes'];
function readOffersWorksheet(book){
 const sheet=book.Sheets.Offers;if(!sheet)return null;
 const grid=XLSX.utils.sheet_to_json(sheet,{header:1,defval:''});
 if(!grid.length||!OFFER_HEADERS.every((name,index)=>grid[0][index]===name))throw Error('An existing Offers worksheet has different columns. Rename that worksheet before saving so its contents are preserved.');
 const result=new Map();
 for(const row of grid.slice(1)){
  if(row.every(v=>v===''||v==null))continue;
  const id=String(row[0]??'').trim();if(!id)throw Error('Every row in Offers needs an Item ID.');
  const offer=normalizeOffers([{amount:row[2],buyer:row[3],notes:row[4]}])[0];
  if(!result.has(id))result.set(id,[]);
  result.get(id).push(offer);
 }
 return result;
}
function writeOffersWorksheet(book,data){
 // Refuse to overwrite an unrelated worksheet with the same name.
 readOffersWorksheet(book);
 const rows=[OFFER_HEADERS,...data.flatMap(item=>normalizeOffers(item.offers).map(o=>[item.id,item.name,o.amount,o.buyer,o.notes]))];
 const sheet=XLSX.utils.aoa_to_sheet(rows);
 sheet['!cols']=[{wch:14},{wch:36},{wch:18},{wch:28},{wch:55}];
 sheet['!autofilter']={ref:sheet['!ref']};
 for(let row=1;row<rows.length;row++){sheet[XLSX.utils.encode_cell({r:row,c:2})].z='$#,##0.00';}
 if(!book.Sheets.Offers)book.SheetNames.push('Offers');
 book.Sheets.Offers=sheet;
}
function inventorySnapshot(data){
 return JSON.stringify(data.map(item=>Object.fromEntries(columns.map(key=>[key,key==='offers'?normalizeOffers(item.offers):['retail','ask','min','sale'].includes(key)?Number(item[key]||0):String(item[key]??'')]))).sort((a,b)=>a.id.localeCompare(b.id)));
}
async function readSharedWorkbook(stage){
 const raw=await graph('/shares/'+shareId+'/driveItem',{},stage);
 const meta=raw.remoteItem||raw,download=meta['@microsoft.graph.downloadUrl']||raw['@microsoft.graph.downloadUrl'];
 if(!download||!meta.eTag)throw Error('Microsoft did not provide the information needed to verify the workbook.');
 const response=await fetch(download,{cache:'no-store'});
 if(!response.ok){const error=Error('The saved workbook could not be downloaded for verification.');error.status=response.status;error.stage=stage;throw error;}
 const book=XLSX.read(await response.arrayBuffer(),{type:'array',cellStyles:true,cellNF:true});
 const inventory=parseInventory(book);
 const afterRaw=await graph('/shares/'+shareId+'/driveItem',{},stage),after=afterRaw.remoteItem||afterRaw;
 if(after.eTag!==meta.eTag)throw Error('The workbook changed during verification. Check Excel, then reload.');
 return {book,inventory,meta};
}

function parseInventory(book){
 const name=book.Sheets.Inventory?'Inventory':book.SheetNames[0],sheet=book.Sheets[name];
 if(!sheet||!sheet['!ref'])throw Error('No inventory worksheet was found.');
 const grid=XLSX.utils.sheet_to_json(sheet,{header:1,defval:''}),header=grid[0].map(x=>String(x).trim());
 for(const key of columns.filter(k=>k!=='offers'))if(!header.includes(key))throw Error('The spreadsheet must include these column headers: '+columns.join(', '));
 if(new Set(header).size!==header.length)throw Error('Duplicate column headers were found.');
 const data=XLSX.utils.sheet_to_json(sheet,{defval:''}).filter(x=>columns.some(k=>x[k]!==''&&x[k]!=null));
 const seen=new Set();
 const offersByItem=readOffersWorksheet(book);
 const parsed=data.map(x=>{
  const id=String(x.id??'').trim();if(!id||seen.has(id)||!String(x.name??'').trim()||!statuses.includes(x.status))throw Error('Invalid item, status, or duplicate ID in the spreadsheet.');
  seen.add(id);
  const result={...x,id,room:String(x.room||'Other'),posted:dateText(x.posted),date:dateText(x.date),offers:offersByItem===null?normalizeOffers(x.offers):(offersByItem.get(id)||[])};
  for(const key of ['retail','ask','min','sale']){
   if(x[key]===''||x[key]==null){result[key]=key==='sale'?null:0;continue;}
   const n=Number(x[key]);if(!Number.isFinite(n)||n<0)throw Error('Invalid price for '+id);result[key]=n;
  }
  return result;
 });
 if(offersByItem)for(const id of offersByItem.keys())if(!seen.has(id))throw Error('Offers worksheet refers to an unknown item ID: '+id);
 return {name,parsed,header,grid};
}
async function loadRemote(){
 setBusy(true);
 try{
  clearData();gate('Loading spreadsheet…','Checking access with Microsoft.');
  // Accept the sharing gesture for this signed-in user before requesting file data.
  // The sharing link's existing permissions remain the authority for access.
  const shared=await graph('/shares/'+shareId+'/driveItem',{headers:{Prefer:'redeemSharingLink'}},'Opening the shared spreadsheet');
  const meta=shared.remoteItem||shared;
  if(!meta.file||!meta.name.toLowerCase().endsWith('.xlsx'))throw Error('The linked file must be an .xlsx workbook.');
  if(meta.size>10*1024*1024)throw Error('This dashboard supports inventory workbooks up to 10 MB.');
  if(!meta.eTag||!meta.parentReference?.driveId)throw Error('Microsoft did not return the file information needed for saving.');
  drivePath='/drives/'+encodeURIComponent(meta.parentReference.driveId)+'/items/'+encodeURIComponent(meta.id);
  const download=meta['@microsoft.graph.downloadUrl']||shared['@microsoft.graph.downloadUrl'];if(!download)throw Error('Microsoft did not provide a download link.');
  const response=await fetch(download,{cache:'no-store'});if(!response.ok)throw Error('The spreadsheet download failed. Refresh and try again.');
  const book=XLSX.read(await response.arrayBuffer(),{type:'array',cellStyles:true,cellNF:true});
  const inventory=parseInventory(book);
  const afterRaw=await graph('/shares/'+shareId+'/driveItem',{},'Checking the shared spreadsheet version');
  const after=afterRaw.remoteItem||afterRaw;
  if(after.eTag!==meta.eTag)throw Error('The spreadsheet changed while loading. Please try again.');
  workbook=book;sheetName=inventory.name;version=meta.eTag;items=inventory.parsed;dirty=false;ready=true;
  const actualRooms=[...new Set([...rooms,...items.map(x=>x.room)])];$('room').innerHTML=opts(['All rooms',...actualRooms]);
  render();$('dashboard').hidden=false;$('access').hidden=true;
  notice('Loaded from OneDrive at '+new Date().toLocaleTimeString()+'. Edit items, then click Save to spreadsheet.');
 }catch(e){explain(e);}finally{setBusy(false);}
}
async function reloadRemote(){if(busy)return;if(dirty&&!confirm('Discard unsaved edits and reload the spreadsheet?'))return;await loadRemote();}
function updatedWorkbook(){
 const copy=XLSX.read(XLSX.write(workbook,{bookType:'xlsx',type:'array',cellStyles:true}),{type:'array',cellStyles:true,cellNF:true});
 const sheet=copy.Sheets[sheetName],info=parseInventory(copy);
 if(!info.header.includes('offers')){const col=XLSX.utils.decode_range(sheet['!ref']).e.c+1;info.header[col]='offers';sheet[XLSX.utils.encode_cell({r:0,c:col})]={t:'s',v:'offers'};}
 // Update known columns in their original positions; retain extra columns and other sheets.
 const rowById=new Map();
 info.grid.slice(1).forEach((row,index)=>{if(row[info.header.indexOf('id')]!=='')rowById.set(String(row[info.header.indexOf('id')]).trim(),index+1);});
 let appendRow=XLSX.utils.decode_range(sheet['!ref']).e.r+1;
 for(const item of items){
  const row=rowById.has(item.id)?rowById.get(item.id):appendRow++;
  for(const key of columns){
   const address=XLSX.utils.encode_cell({r:row,c:info.header.indexOf(key)});
   const prior=sheet[address],value=key==='offers'?JSON.stringify(normalizeOffers(item.offers)):item[key]??'';
   const cell={...(prior||{}),t:typeof value==='number'?'n':'s',v:value};
   delete cell.f;delete cell.w;delete cell.h;delete cell.r;
   // ISO date text should not inherit an Excel numeric date display format.
   if(key==='date'||key==='posted')cell.z='@';
   sheet[address]=cell;
  }
 }
 const range=XLSX.utils.decode_range(sheet['!ref']);range.e.r=Math.max(range.e.r,appendRow-1);range.e.c=Math.max(range.e.c,info.header.indexOf('offers'));sheet['!ref']=XLSX.utils.encode_range(range);
 writeOffersWorksheet(copy,items);
 return copy;
}
async function saveRemote(){
 if(busy)return false;
 if(!ready){notice('Sign in and load the spreadsheet before saving.','error');return false;}
 if(!dirty&&workbook.Sheets.Offers){notice('No unsaved changes.');return true;}
 setBusy(true);
 notice('Saving to OneDrive… Keep this page open.');
 try{
  const latestRaw=await graph('/shares/'+shareId+'/driveItem',{},'Checking the spreadsheet before saving');
  const latest=latestRaw.remoteItem||latestRaw;
  if(latest.eTag!==version){const e=Error('The spreadsheet changed since you loaded it. Export your edits, then refresh before trying again.');e.status=412;throw e;}
  const expected=inventorySnapshot(items);
  const next=updatedWorkbook(),bytes=new Uint8Array(XLSX.write(next,{bookType:'xlsx',type:'array',cellStyles:true}));
  // This app supports small workbooks; send them directly to the existing item's content endpoint.
  const uploaded=await graph(drivePath+'/content',{method:'PUT',headers:{'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','If-Match':version},body:bytes},'Uploading the updated workbook');
  if(!uploaded?.id)throw Error('Microsoft did not confirm the workbook upload.');
  const expectedId=latest.id;
  if(uploaded.id!==expectedId)throw Error('Microsoft returned a different file after uploading. The save needs checking.');
  notice('Upload finished. Reading OneDrive back to verify your changes…');
  let verified=null;
  for(let attempt=0;attempt<3;attempt++){
   if(attempt)await new Promise(resolve=>setTimeout(resolve,700*attempt));
   const result=await readSharedWorkbook('Verifying the saved spreadsheet');
   if(result.meta.id!==expectedId)throw Error('The sharing link returned a different file during verification.');
   if(result.book.Sheets.Offers&&inventorySnapshot(result.inventory.parsed)===expected){verified=result;break;}
  }
  if(!verified)throw Error('OneDrive has not returned the changes you just saved. Saving is NOT confirmed.');
  workbook=verified.book;sheetName=verified.inventory.name;version=verified.meta.eTag;items=verified.inventory.parsed;dirty=false;
  render();
  notice('Saved and verified in OneDrive at '+new Date().toLocaleTimeString()+'. Offers are on the Offers worksheet.','success');
  return true;
 }catch(e){dirty=true;explain(e,true);return false;}finally{setBusy(false);}
}
async function signIn(){
 if(busy)return;setBusy(true);
 try{
  const result=await auth.loginPopup({scopes:SCOPES,prompt:'select_account'});account=result.account;auth.setActiveAccount(account);
  $('accountLabel').textContent='Signed in: '+(account.username||account.name||'Microsoft account');$('signout').hidden=false;$('signin').textContent='Load spreadsheet again';
  await loadRemote();
 }catch(e){if(e.errorCode==='user_cancelled')gate('Sign-in cancelled','Click Sign in with Microsoft when you are ready.');else explain(e);}
 finally{setBusy(false);}
}
async function signOut(){
 if(busy)return;if(dirty&&!confirm('Sign out and discard unsaved edits?'))return;
 const previous=account;clearData();account=null;$('accountLabel').textContent='';$('signout').hidden=true;$('signin').textContent='Sign in with Microsoft';gate('Sign in to load your inventory','Use a Microsoft account with access to the spreadsheet.');
 try{await auth.logoutPopup({account:previous,postLogoutRedirectUri:REDIRECT_URI});}catch(e){gate('Signed out of the dashboard','Microsoft sign-out did not finish. Close this tab if you are using a shared computer.');}
}
window.addEventListener('beforeunload',e=>{if(dirty||busy){e.preventDefault();e.returnValue='';}});
async function initialize(){
 try{
  if(typeof msal==='undefined'||typeof XLSX==='undefined')throw Error('A required library could not load. Check your connection and refresh.');
  auth=new msal.PublicClientApplication({auth:{clientId:'958f3b05-84ad-439b-af6f-9dc17c073130',authority:'https://login.microsoftonline.com/common',redirectUri:REDIRECT_URI},cache:{cacheLocation:'sessionStorage'}});
  await auth.$('saveSpreadsheetButton').onclick=()=>saveRemote();
initialize();
 }catch(e){gate('Unable to start dashboard',e.message);$('signin').disabled=true;}
}
initialize();

