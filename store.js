import * as dbx from './dropbox.js?v=2026-12-17.1';
import {uid,now,clone,projectDefaults,validateExpense,validateSettings,decorate,finalReady,hash,version,contentHash,fields} from './model.js?v=2026-12-17.1';
import {buildWorkbook,readWorkbook,readUpload} from './workbook.js?v=2026-12-17.1';
// A project is one event's FINANCE folder: /PROJECTS/<year>/<event>/<nn FINANCE>/Master Finance.xlsx.
// The app refers to it by the master file's Dropbox ID ("key"); the workbook keeps its own project ID.
let projects=[],cache=new Map(),imports=new Map(),known=new Map(),recalledFor,accessCache=new Map(),writing=false;
const MAX=2000,ACCESS_TTL=5*60*1000;
const bytes64=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0));
const masterPath=p=>p.path+'/'+dbx.MASTER;
// Projects this device has seen, per signed-in account. Dropbox search can briefly miss a master that
// was just saved, so a known project is checked directly instead of being dropped from the list.
// The list is kept under the Dropbox account ID, never the email: one email can belong to several accounts.
// Without an account ID the list stays in memory only.
const KNOWN='12wired-known-projects:';
const knownKey=async()=>{const id=(await dbx.whoAmI()).id;return id?KNOWN+id:null};
function readList(key,into){try{for(const p of JSON.parse(localStorage.getItem(key)||'[]'))if(p&&typeof p.id==='string'&&dbx.isFinanceFolder(p.path)&&!into.has(p.id))into.set(p.id,{id:p.id,path:p.path,year:String(p.year),event:String(p.event),name:String(p.name)})}catch{}}
async function recall(){const key=await knownKey();if(recalledFor===key)return;recalledFor=key;known=new Map();if(key)readList(key,known)}
// Versions before 17 Dec 2026 kept the list under the email. Only after this account has reached PROJECTS do its
// entries join the account's list; each is then checked against what this account can open. The email entry is removed.
async function adoptEmailList(){if(!recalledFor)return;const email=(await dbx.whoAmI()).email;if(!email)return;readList(KNOWN+email,known);try{localStorage.removeItem(KNOWN+email)}catch{}}
async function remember(){const key=await knownKey();if(!key)return;try{localStorage.setItem(key,JSON.stringify([...known.values()]))}catch{}}
const byYear=(a,b)=>b.year.localeCompare(a.year)||a.event.localeCompare(b.event);
function find(key){const p=projects.find(p=>p.id===key);if(!p)throw Error('Project not found. Refresh the project list.');return p}
async function access(p,fresh=false){const c=accessCache.get(p.id);if(!fresh&&c&&Date.now()-c.at<ACCESS_TTL)return c.value;const value=await dbx.checkAccess(p.path);accessCache.set(p.id,{at:Date.now(),value});return value}
async function load(key){const p=find(key),{bytes,meta}=await dbx.download(masterPath(p));const data=await readWorkbook(bytes);Object.assign(data,{revision:meta.rev,path:p.path,key,event:p.event,year:p.year,access:await access(p)});const who=await dbx.whoAmI();data.account={name:who.name,email:who.email};
 // Mark attached files that are no longer in the FINANCE folder (deleted or moved in Dropbox by hand).
 try{const have=new Set((await dbx.financeFiles(p.path)).map(f=>f.path.toLowerCase()));for(const d of data.documents)d.missing=!String(d.path).startsWith('/')&&!have.has(String(d.path).toLowerCase())}catch{}decorate(data);
 cache.set(key,data);return clone(data)}
async function unchanged(key,expected){const data=await load(key);if(!expected||data.revision!==expected)throw Error('This master changed in Dropbox. Your changes were not saved. Close this form, refresh from Dropbox and review the latest values before retrying.');return data}
async function save(data,message){if(data.expenses.length>MAX)throw Error('Pilot limit: 2,000 expenses per project');data.history.unshift({at:now(),message});data.history=data.history.slice(0,100);const bytes=await buildWorkbook(data);const meta=await dbx.upload(masterPath(data),bytes,data.revision);data.revision=meta.rev;cache.set(data.key,clone(decorate(data)));return data}
// Rows typed into a report sheet in Excel would be wiped when the app rebuilds that sheet, so saving pauses
// until someone reviews them (copy into Expenses, or let them go).
function pausedBySheets(data){const names=data.sheetEdits.map(x=>x.sheet).join(', ');return `Someone typed in the ${names} sheet in Excel. Saving is paused so those rows are not lost. Open Overview and review them first.`}
function expense(data,id,v){const e=data.expenses.find(e=>e.id===id);if(!e||e.version!==v)throw Error('This expense changed. Refresh and reopen it before saving.');return e}
const ownDocument=(data,d)=>{try{return dbx.documentPath(data.path,d.path)}catch{throw Error('Supporting document '+d.name+' is outside this event’s FINANCE folder. Reattach it.')}};
export async function api(route,r){
 if(route==='projects'){
  await recall();const listed=await dbx.listProjects();await adoptEmailList();for(const p of listed)known.set(p.id,p);
  for(const p of [...known.values()]){if(listed.some(x=>x.id===p.id))continue;try{const meta=await dbx.rpc('files/get_metadata',{path:dbx.safePath(masterPath(p))});if(meta['.tag']!=='file'||meta.id!==p.id)known.delete(p.id)}catch(e){if(e instanceof dbx.DropboxError&&e.status===409)known.delete(p.id)}}
  await remember();projects=[...known.values()].sort(byYear);return projects.map(p=>({id:p.id,name:p.name,demo:false}))}
 if(route==='events')return dbx.listEvents();
 if(route==='project/check')return checkEvent(String(r?.event||''));
 if(route.startsWith('dropbox-files?'))return dropboxFiles(new URLSearchParams(route.split('?')[1]).get('project'));
 if(route.startsWith('state?'))return load(new URLSearchParams(route.split('?')[1]).get('project'));
 if(writing)throw Error('A save is already in progress. Please wait.');writing=true;
 try{return await action(route,r)}finally{writing=false}
}
// The event's FINANCE folder. It may be restricted to a few people, or open to everyone who can open
// PROJECTS (Lalala 2027: other teams file quotations there). An open folder is used only after the person
// creating the project confirms it. The app never deletes, moves or renames anything in the folder: it
// creates a subfolder only when it is missing, and saves new files without overwriting.
async function financeFor(event){if(!dbx.isEventPath(event))throw Error('Choose an event folder');const fin=await dbx.findFinanceFolder(event);if(!fin)throw Error('This event folder has no FINANCE folder. Ask the CEO to add one (for example 09 FINANCE), then try again.');if(fin.noAccess)throw Error('You are not on the access list of this event’s FINANCE folder.');return fin}
async function checkEvent(event){const fin=await financeFor(event);const [check,items]=await Promise.all([dbx.checkAccess(fin.path),dbx.folderContents(fin.path)]);
 const folders=items.filter(x=>x.folder).map(x=>x.name).sort((a,b)=>a.localeCompare(b)),has=n=>folders.some(f=>f.toLowerCase()===n.toLowerCase()),master=items.some(x=>!x.folder&&x.name.toLowerCase()===dbx.MASTER.toLowerCase()),subs=[dbx.SUBFOLDERS.quotations,dbx.SUBFOLDERS.reports];
 return {folder:fin.name,path:fin.path,restricted:check.restricted,restrictedAt:check.restrictedAt||'',error:check.error||'',master,existing:folders,reuse:subs.filter(has),add:master?[]:[...subs.filter(n=>!has(n)),dbx.MASTER],kindFolders:Object.values(dbx.KIND_FOLDERS)}}
async function action(route,r){
 if(route==='project/new'){
  const event=String(r.event||'');const fin=await financeFor(event);
  const check=await dbx.checkAccess(fin.path);
  const [, ,year,eventName]=event.split('/'),name=String(r.name||'').trim()||eventName;
  const label=eventName.includes(year)?eventName:`${eventName} (${year})`;
  try{const meta=await dbx.rpc('files/get_metadata',{path:dbx.safePath(fin.path+'/'+dbx.MASTER)});if(meta['.tag']==='file'){const entry={id:meta.id,path:fin.path,year,event:eventName,name:label};known.set(entry.id,entry);await remember();if(!projects.some(x=>x.id===entry.id))projects.push(entry);accessCache.set(entry.id,{at:Date.now(),value:check});return {id:entry.id,name:entry.name,existed:true}}}catch(e){if(!(e instanceof dbx.DropboxError&&e.status===409))throw e}
  if(check.restricted!==true&&!r.openFolder)throw Error(check.restricted===false?'This FINANCE folder is open to everyone who can open PROJECTS. Tick the box to confirm that is intended, then create the project.':'Could not confirm who can open this FINANCE folder. '+(check.error||'')+' Tick the box to create the project anyway.');
  const p=projectDefaults(name);if(check.restricted!==true){const who=await dbx.whoAmI();p.openFolder={by:who.name||who.email||'',at:now()}}
  for(const sub of dbx.APP_FOLDERS)await dbx.ensureFolder(fin.path+'/'+sub);
  const data={project:p,expenses:[],documents:[],history:[{at:now(),message:'Created project in Dropbox'}],path:fin.path};
  let meta;try{meta=await dbx.upload(fin.path+'/'+dbx.MASTER,await buildWorkbook(data))}catch(e){if(e instanceof dbx.DropboxError&&e.summary.includes('conflict'))throw Error('This event already has Master Finance.xlsx in its FINANCE folder. Refresh from Dropbox to open it.');throw e}
  const entry={id:meta.id,path:fin.path,year,event:eventName,name:label};known.set(entry.id,entry);await remember();projects.push(entry);accessCache.set(entry.id,{at:Date.now(),value:check});return {id:entry.id,name:entry.name};
 }
 if(route==='import/read'){const sheets=await readUpload(r.name,bytes64(r.content)),id=uid();imports.set(id,{id,project:r.project,name:r.name,sheets});return {id,sheets}}
 if(route==='import/preview'){
  const obj=imports.get(r.id);if(!obj||obj.project!==r.project)throw Error('Read the spreadsheet again');const data=await load(r.project),rows=obj.sheets[r.sheet];if(!rows||!Number.isInteger(r.header)||r.header<1||r.header>rows.length)throw Error('Choose a valid header row');const mapping=r.mapping;for(const col of Object.values(mapping))if(col!==''&&(!/^\d+$/.test(String(col))||Number(col)>249))throw Error('Invalid column mapping');const out=[],seen=new Set();
  for(let i=r.header;i<rows.length;i++){
   const raw=Object.fromEntries(Object.entries(mapping).map(([k,col])=>[k,col===''?'':rows[i][Number(col)]??'']));const desc=String(raw.description||'').trim();if(!desc||/^(sub\s*total|grand\s*total|total|balance|diff|control)\b/i.test(desc))continue;raw.category=raw.category||r.defaultCategory;raw.taxAmount=raw.taxAmount===''||raw.taxAmount==null?0:raw.taxAmount;raw.paid=raw.paid===''||raw.paid==null?0:raw.paid;raw.date=parseDate(raw.date);raw.taxType=raw.taxType||'Imported — review treatment';raw.unit=raw.unit||'package';const sourceKey=obj.name+'|'+r.sheet+'|'+(i+1);let e,errors=[];try{e=validateExpense(raw,data.project.id)}catch(err){e=raw;errors=[err.message]}
   const matches=data.expenses.filter(x=>x.sourceKey===sourceKey||(raw.reference&&x.reference===String(raw.reference).trim())||(x.vendor.toLowerCase()===String(raw.vendor||'').toLowerCase()&&x.description.toLowerCase()===desc.toLowerCase()&&x.date===raw.date)).map(x=>({id:x.id,description:x.description,billable:x.billable,version:x.version}));const sig=JSON.stringify([raw.reference,raw.vendor,desc,raw.date,raw.billable]);const duplicate=seen.has(sig);seen.add(sig);out.push({row:i+1,expense:e,errors,matches,duplicate,action:errors.length||matches.length||duplicate?'skip':'new',sourceKey});if(out.length>MAX)throw Error('Import at most 2,000 expenses per batch')
  }obj.rows=out;obj.mapped=new Set(Object.entries(mapping).filter(([,col])=>col!=='').map(([k])=>k));obj.sheet=r.sheet;obj.revision=data.revision;return {rows:out};
 }
 const data=await unchanged(r.project,route==='import/commit'?imports.get(r.id)?.revision:r.revision);
 if(data.sheetEdits?.length&&route!=='sheets/resolve')throw Error(pausedBySheets(data));
 if(route==='sheets/rebuild'){if(!data.sheetsBehind?.length)return {updated:[]};const names=data.sheetsBehind;await save(data,`Updated the ${names.join(', ')} sheet${names.length>1?'s':''} after changes in the Expenses sheet in Excel`);return {updated:names}}
 if(route==='sheets/resolve'){
  const edits=data.sheetEdits||[];if(!edits.length)throw Error('Nothing to review: the report sheets match the Expenses sheet.');
  const add=new Set(Array.isArray(r.add)?r.add:[]),remove=new Set(Array.isArray(r.remove)?r.remove:[]),rows=edits.flatMap(x=>x.added),removable=new Set(edits.flatMap(x=>x.removed.map(y=>y.id)));
  for(const ref of add)if(!rows.some(x=>x.ref===ref))throw Error('That sheet changed. Refresh and review again.');
  for(const id of remove)if(!removable.has(id))throw Error('That expense cannot be removed here.');
  let copied=0;for(const x of rows){if(!add.has(x.ref))continue;if(x.error)throw Error(`Row ${x.row} of the ${x.raw.category} sheet cannot be copied: ${x.error}`);const e=validateExpense(x.raw,data.project.id);e.source=`Typed in the ${x.raw.category} sheet`;e.documentChecked=false;e.version=await version(e);data.expenses.push(e);copied++}
  data.expenses=data.expenses.filter(e=>!remove.has(e.id));data.sheetEdits=[];const dropped=rows.length-copied;
  await save(data,`Reviewed rows typed in the report sheets: copied ${copied} into Expenses`+(remove.size?`, removed ${remove.size} from Expenses`:'')+(dropped?`, left out ${dropped}`:''));
  return {copied,removed:remove.size,dropped};
 }
 if(route==='project/save'){data.project=validateSettings(r.values,data.project);await save(data,'Updated project settings');return data.project}
 if(route==='expense/save'){
  const raw=r.expense,old=raw.id?expense(data,raw.id,raw.version):null;const e=validateExpense(raw,data.project.id,old);
  // A tick given in this save counts. A tick left over from before is cleared when the amounts or details change.
  const fresh=!!raw.documentChecked&&!old?.documentChecked;if(old&&!fresh&&await contentHash(e)!==await contentHash(old))e.documentChecked=false;
  const link=Array.isArray(r.link)?r.link:[],files=checkFiles(r.files);if(link.length>20)throw Error('Too many linked documents');
  for(const id of link){if(!data.documents.some(d=>d.id===id))throw Error('A linked document is missing from the master. Refresh and try again.');if(!e.documents.includes(id))e.documents.push(id)}
  // Remove: the file comes off this expense; the file itself stays in Dropbox.
  const unlink=Array.isArray(r.unlink)?r.unlink.map(String):[];const had=e.documents.length;e.documents=e.documents.filter(id=>!unlink.includes(id));const removed=had-e.documents.length;
  const picks=checkPicks(r.pick);if(files.length+picks.length>5)throw Error('Attach at most 5 files in one save');const ctx={};
  const added=[];for(const f of files){const d=await storeDocument(data,e,f,ctx);added.push(d);if(!e.documents.includes(d.id))e.documents.push(d.id)}
  for(const p of picks){const d=await linkDocument(data,p);added.push(d);if(!e.documents.includes(d.id))e.documents.push(d.id)}
  if((added.length||removed)&&!fresh)e.documentChecked=false;
  e.version=await version(e);data.expenses=old?data.expenses.map(x=>x.id===old.id?e:x):[...data.expenses,e];
  try{await save(data,(old?'Updated':'Added')+' expense: '+e.description+(added.length?` with ${added.length} document${added.length>1?'s':''}`:'')+(removed?`; removed ${removed} file${removed>1?'s':''} from it (still in Dropbox)`:''))}catch(err){if(added.length)throw Error('The document is in the FINANCE folder, but the expense could not be saved. Refresh and save again. '+err.message);throw err}
  return {...e,added:added.length,linkedInstead:ctx.found||[]};
 }
 if(route==='expense/delete'){expense(data,r.id,r.version);data.expenses=data.expenses.filter(e=>e.id!==r.id);await save(data,'Removed expense from master; supporting files retained');return {ok:true}}
 if(route==='document/add'){
  const e=expense(data,r.expense,r.version);const d=await storeDocument(data,e,r);
  if(!e.documents.includes(d.id))e.documents.push(d.id);e.documentChecked=false;e.version=await version(e);try{await save(data,'Attached '+d.kind.toLowerCase()+': '+d.name)}catch(err){throw Error('The file is in the FINANCE folder ('+d.path.split('/')[0]+'), but its expense link could not be saved. Refresh and attach it again. '+err.message)}return d;
 }
 if(route==='import/commit'){const obj=imports.get(r.id);if(!obj||obj.project!==r.project||obj.committed)throw Error('This import was already used. Read it again.');const files=checkFiles(r.files);if(r.documentChecked&&!files.length)throw Error('Attach the document you checked these rows against, or untick the box.');const choices=new Map(r.choices.map(x=>[x.row,x.action])),targets=new Set(),made=[];let count=0,updated=0;for(const entry of obj.rows){const choice=choices.get(entry.row)||'skip';if(choice==='skip')continue;if(entry.errors.length)throw Error('Correct invalid rows before importing');let old=null;if(choice!=='new'){if(targets.has(choice))throw Error('Two rows cannot update the same expense');targets.add(choice);const match=entry.matches.find(m=>m.id===choice);if(!match)throw Error('Unknown import update target');old=expense(data,choice,match.version)}const kept=old?Object.fromEntries(fields.filter(k=>!obj.mapped.has(k)).map(k=>[k,old[k]])):{};const e=validateExpense({...entry.expense,...kept},data.project.id,old);e.source=obj.name+' / '+obj.sheet;e.sourceKey=entry.sourceKey;e.documentChecked=false;made.push(e);data.expenses=old?data.expenses.map(x=>x.id===old.id?e:x):[...data.expenses,e];count++;if(old)updated++}if(!count)throw Error('Choose at least one row to import');
  const docs=[],ctx={};for(const f of files)docs.push(await storeDocument(data,{vendor:made[0].vendor,description:made[0].reference||'Imported items'},f,ctx));
  for(const e of made){for(const d of docs)if(!e.documents.includes(d.id))e.documents.push(d.id);e.documentChecked=!!r.documentChecked&&docs.length>0;e.version=await version(e)}
  try{await save(data,'Imported '+(count-updated)+' new and updated '+updated+' expenses'+(docs.length?`, with ${docs.length===1?'one document':docs.length+' documents'} attached to each`:''))}catch(err){if(docs.length)throw Error('The document is in the FINANCE folder, but the import could not be saved. Refresh and import again. '+err.message);throw err}
  obj.committed=true;return {count,updated,attached:docs.length}}
 throw Error('Unknown operation');
}
function checkFiles(files){if(files==null)return [];if(!Array.isArray(files))throw Error('Unexpected file list');if(files.length>5)throw Error('Attach at most 5 files in one save');for(const f of files){if(!['Invoice','Quotation','Payment evidence','Other'].includes(f?.kind))throw Error('Choose a document type');if(!String(f.content||'').length||String(f.content).length>Math.ceil(15*1024*1024/3)*4)throw Error('Choose a file up to 15 MB')}return files}
// Uploads one supporting document into the FINANCE folder (once per file and type) and records it in the master data.
const DOC_KINDS=['Invoice','Quotation','Payment evidence','Other'];
// Files in the FINANCE folder for "Choose from Dropbox", newest first, with how many expenses use each.
async function dropboxFiles(key){const data=cache.get(key)||await load(key);const used=new Map();for(const e of data.expenses)for(const id of e.documents)used.set(id,(used.get(id)||0)+1);
 return (await dbx.financeFiles(data.path)).map(f=>{const d=data.documents.find(x=>x.path.toLowerCase()===f.path.toLowerCase());return {path:f.path,name:f.name,size:f.size,modified:f.modified,attached:d?used.get(d.id)||0:0,byApp:!!d&&!d.linked}}).sort((a,b)=>String(b.modified).localeCompare(String(a.modified)))}
// Link a file that is already in the FINANCE folder (for example a quotation another team's automation saved)
// where it is: nothing is copied, moved or renamed. The app reads it once to fingerprint it, unless known.
async function linkDocument(data,p,known=null){if(!DOC_KINDS.includes(p?.kind))throw Error('Choose a document type');const rel=String(p.path||'');const full=dbx.documentPath(data.path,rel);
 const had=data.documents.find(x=>x.path.toLowerCase()===rel.toLowerCase());if(had)return had;
 let size=known?.size,sha256=known?.sha256;if(!sha256){const {bytes}=await dbx.download(full);if(bytes.length>15*1024*1024)throw Error('Choose a file up to 15 MB');size=bytes.length;sha256=await hash(bytes)}
 const d={id:(await hash('link:'+rel.toLowerCase())).slice(0,32),project:data.project.id,name:rel.split('/').pop().slice(0,200),kind:p.kind,size,sha256,path:rel,linked:true,created:now()};data.documents.push(d);return d}
function checkPicks(list){const p=Array.isArray(list)?list:[];if(p.length>5)throw Error('Attach at most 5 files in one save');return p.map(x=>({path:String(x?.path||''),kind:String(x?.kind||'')}))}
async function storeDocument(data,e,f,ctx={}){
 if(!DOC_KINDS.includes(f.kind))throw Error('Choose a document type');const bytes=bytes64(String(f.content||''));if(!bytes.length||bytes.length>15*1024*1024)throw Error('Choose a file up to 15 MB');
 const sha256=await hash(bytes),same=data.documents.filter(x=>x.sha256===sha256&&x.kind===f.kind);
 for(const d of same)if(await dbx.exists(dbx.documentPath(data.path,d.path)))return d;
 // The same file may already be in the FINANCE folder, saved by someone else: link it instead of uploading a copy.
 const fp=await dbx.dropboxHash(bytes);ctx.files=ctx.files||await dbx.financeFiles(data.path);const there=ctx.files.find(x=>x.hash===fp&&x.size===bytes.length);
 if(there){const d=await linkDocument(data,{path:there.path,kind:f.kind},{size:bytes.length,sha256});(ctx.found=ctx.found||[]).push(d.path);return d}
 const old=same.find(x=>!x.linked);await dbx.ensureFolder(data.path+'/'+dbx.folderFor(f.kind));
 const id=old?old.id:(await hash(sha256+f.kind)).slice(0,32),rel=dbx.folderFor(f.kind)+'/'+dbx.documentFileName({vendor:e.vendor,description:e.description,kind:f.kind,id,original:f.name}),path=dbx.documentPath(data.path,rel);
 try{await dbx.upload(path,bytes)}catch(err){if(!(err instanceof dbx.DropboxError&&err.summary.includes('conflict')))throw err;const existing=await dbx.download(path);if(await hash(existing.bytes)!==sha256)throw Error('A different document already exists at this path')}
 if(old){Object.assign(old,{path:rel,name:String(f.name||'document').slice(0,200),size:bytes.length,created:now()});return old}
 const d={id,project:data.project.id,name:String(f.name||'document').slice(0,200),kind:f.kind,size:bytes.length,sha256,path:rel,created:now()};data.documents.push(d);return d}
function parseDate(value){const s=String(value||'').trim();const m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);return m?`${m[3].length===2?'20'+m[3]:m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`:s}
const stamp=(d=new Date())=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')} ${[d.getHours(),d.getMinutes(),d.getSeconds()].map(n=>String(n).padStart(2,'0')).join('.')}`;
export async function exportReportFile(key,revision,final){if(writing)throw Error('Wait for the current save to finish');writing=true;try{const data=await unchanged(key,revision);if(data.sheetEdits?.length)throw Error(pausedBySheets(data));if(final&&!finalReady(data))throw Error('Final report blocked: every vendor cost needs a cost type and a checked invoice or quotation, every 12WIRED row needs its amount from the project head, and billing settings must be confirmed.');if(final){const evidence=data.documents.filter(d=>['Invoice','Quotation'].includes(d.kind)&&data.expenses.some(e=>e.documents.includes(d.id)));for(const d of evidence){const path=ownDocument(data,d);try{const meta=await dbx.rpc('files/get_metadata',{path});if(meta['.tag']!=='file')throw Error('Not a file')}catch{throw Error('Supporting document unavailable in Dropbox: '+d.name+'. Reattach it before final export.')}}}const bytes=await buildWorkbook(data,{master:false,final});const filename=`${dbx.fileName(data.project.name)} - ${final?'Final':'Draft'} report - ${stamp()}.xlsx`;await dbx.upload(data.path+'/'+dbx.SUBFOLDERS.reports+'/'+filename,bytes);return {bytes,filename}}finally{writing=false}}
export async function documentFile(key,id){const data=cache.get(key);const d=data?.documents.find(x=>x.id===id);if(!d)throw Error('Document not found. Refresh first.');return {bytes:(await dbx.download(ownDocument(data,d))).bytes,filename:d.name}}
export async function masterFile(key){const p=find(key);return {bytes:(await dbx.download(masterPath(p))).bytes,filename:dbx.MASTER}}
export async function folderAccess(key){return access(find(key),true)}
