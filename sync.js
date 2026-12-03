/* Abgleich mit SharePoint (Teams-Kanal "Begehungen") über Microsoft Graph.
   Lokal gespeichert wird immer zuerst. Ohne Netz oder Anmeldung bleibt alles auf dem Gerät und wird später nachgeladen. */
const MS={
  clientId:'a43a208b-91d1-47f2-af4d-bbdfab4e87f1',
  tenant:'012df3bc-67b0-4ba1-9aee-84ef49ce99f0',
  host:'findeisbetonbohrservice.sharepoint.com',
  site:'/sites/AMSBau',
  folder:'Begehungen',
  scopes:['User.Read','Sites.ReadWrite.All']
};
const DEL_KEY='findeis-begehungen-del',DRIVE_KEY='findeis-begehungen-drive';
const META=['etag','syncedAt','pdfUp'];
let needLogin=false,forceId=null,folderUrl='',msalApp=null,account=null,driveId=null,syncing=false,syncT=null,lastSync=0,lastErr='';
try{driveId=localStorage.getItem(DRIVE_KEY)||null;folderUrl=localStorage.getItem('findeis-begehungen-url')||''}catch(e){}

const delList=()=>{try{return JSON.parse(localStorage.getItem(DEL_KEY)||'[]')}catch(e){return[]}};
const setDelList=l=>{try{localStorage.setItem(DEL_KEY,JSON.stringify(l))}catch(e){}};
function markDeleted(d){if(d.etag){const l=delList();if(!l.includes(d.id)){l.push(d.id);setDelList(l)}}scheduleSync(1500)}
function needsPdf(d){return !!d.pdfAt&&d.pdfUp!==d.updated}
function needsJson(d){return !d.etag||(d.updated||0)>(d.syncedAt||0)}
function isPending(d){return needsJson(d)||needsPdf(d)}
const pendingCount=()=>store.filter(isPending).length+delList().length;

/* ---------- Anmeldung ---------- */
async function msInit(){
  if(!window.msal){return}
  const redirectUri=location.origin+location.pathname.replace(/index\.html$/,'');
  msalApp=new msal.PublicClientApplication({
    auth:{clientId:MS.clientId,authority:'https://login.microsoftonline.com/'+MS.tenant,redirectUri,navigateToLoginRequestUrl:false},
    cache:{cacheLocation:'localStorage'}});
  try{if(msalApp.initialize)await msalApp.initialize();
    const res=await msalApp.handleRedirectPromise();
    account=(res&&res.account)||null}
  catch(e){lastErr=niceErr(e)}
  // Gemerktes Konto gilt auch ohne Netz oder nach einem Fehler bei der Rückkehr von Microsoft
  try{account=account||msalApp.getAllAccounts()[0]||null;if(account)msalApp.setActiveAccount(account)}catch(e){}
}
function niceErr(e){const m=(e&&e.message)||String(e);
  if(/AADSTS65001|consent/i.test(m))return 'Die Administratorzustimmung für die App fehlt.';
  if(/AADSTS50011|redirect/i.test(m))return 'Die Weiterleitungsadresse ist in Entra nicht eingetragen.';
  if(/Graph 403/.test(m))return 'Kein Zugriff auf den Ordner. Bitte Berechtigung prüfen.';
  if(/Graph 404/.test(m))return 'SharePoint-Website oder Ordner nicht gefunden.';
  return m.slice(0,160)}
function login(){if(!msalApp){toast('Anmeldung nicht verfügbar');return}
  if(!navigator.onLine){toast('Zum Anmelden wird Internet benötigt');return}
  msalApp.loginRedirect({scopes:MS.scopes,prompt:'select_account'})}
function logout(){if(!msalApp||!account)return;msalApp.logoutRedirect({account,postLogoutRedirectUri:location.origin+location.pathname})}
// Fehler, bei denen nur eine neue Anmeldung hilft (z. B. nach Ablauf der 24 Stunden)
function loginExpired(e){
  if(window.msal&&msal.InteractionRequiredAuthError&&e instanceof msal.InteractionRequiredAuthError)return true;
  return /interaction_required|login_required|consent_required|invalid_grant|monitor_window_timeout|no_tokens_found|refresh_token_expired|AADSTS700084|AADSTS70008|AADSTS50058/i.test(((e&&e.errorCode)||'')+' '+((e&&e.message)||''))}
const EXPIRED='Anmeldung abgelaufen. Bitte neu anmelden.';
async function token(){
  try{const r=await msalApp.acquireTokenSilent({scopes:MS.scopes,account});needLogin=false;return r.accessToken}
  catch(e){if(navigator.onLine&&loginExpired(e)){needLogin=true;throw new Error(EXPIRED)}throw e}}
function relogin(){
  if(!navigator.onLine){toast('Zum Anmelden wird Internet benötigt');return}
  msalApp.acquireTokenRedirect({scopes:MS.scopes,account})}

/* ---------- Graph ---------- */
async function graph(path,o={}){
  const t=await token();
  const res=await fetch(path.startsWith('http')?path:'https://graph.microsoft.com/v1.0'+path,{method:o.method||'GET',headers:{Authorization:'Bearer '+t,...(o.headers||{})},body:o.body});
  if(res.status===401){needLogin=true;throw new Error(EXPIRED)}
  if(res.status===404&&o.allow404)return null;
  if(!res.ok)throw new Error('Graph '+res.status+' '+(await res.text()).slice(0,160));
  if(o.raw)return res;
  return res.status===204?null:res.json();
}
let G=graph; // austauschbar, damit sich der Ablauf ohne Microsoft testen lässt
const enc=p=>p.split('/').map(encodeURIComponent).join('/');
async function ensureDrive(){
  if(driveId)return driveId;
  const s=await G(`/sites/${MS.host}:${MS.site}`);
  const d=await G(`/sites/${s.id}/drive`);
  driveId=d.id;try{localStorage.setItem(DRIVE_KEY,driveId)}catch(e){}
  return driveId}
async function listDaten(){
  const out=[];let u=`/drives/${driveId}/root:/${enc(MS.folder+'/_daten')}:/children?$select=id,name,eTag&$top=200`;
  while(u){const r=await G(u,{allow404:true});if(!r)break;out.push(...r.value.filter(i=>/\.json$/.test(i.name)));u=r['@odata.nextLink']||null}
  return out}
const strip=d=>{const c={...d};META.forEach(k=>delete c[k]);return c};
async function putFile(path,body,type){
  return G(`/drives/${driveId}/root:/${enc(path)}:/content`,{method:'PUT',headers:{'Content-Type':type},body})}
async function pushJson(d){
  const at=d.updated;
  const it=await putFile(`${MS.folder}/_daten/${d.id}.json`,JSON.stringify(strip(d)),'application/json');
  d.etag=it.eTag;d.syncedAt=at}
async function pushPdf(d){
  const at=d.updated;const r=buildPdf(d);
  if(r.blob.size>3.8*1024*1024)throw new Error('PDF zu groß für den Upload ('+Math.round(r.blob.size/1048576)+' MB)');
  const year=(d.datum||'').slice(0,4)||'ohne-Datum';
  await putFile(`${MS.folder}/${year}/${r.name}`,r.blob,'application/pdf');
  d.pdfUp=at}
async function pullJson(it){
  const res=await G(`/drives/${driveId}/items/${it.id}/content`,{raw:true});
  const r=await res.json();r.etag=it.eTag;r.syncedAt=r.updated;if(r.pdfAt)r.pdfUp=r.updated;return r}

/* ---------- Abgleich ---------- */
async function sync(){
  if(syncing||!account||!navigator.onLine)return;
  syncing=true;lastErr='';updateSyncUI();
  try{
    await ensureDrive();
    const items=await listDaten();
    const remote=new Map(items.map(i=>[i.name.replace(/\.json$/,''),i]));
    // lokal gelöschte Begehungen auch auf dem Server entfernen
    const dels=delList();
    for(const id of dels){const it=remote.get(id);if(it){await G(`/drives/${driveId}/items/${it.id}`,{method:'DELETE'});remote.delete(id)}}
    setDelList([]);
    const editing=d=>view==='form'&&cur&&cur.id===d.id&&forceId!==d.id;
    // Server -> Gerät
    for(const [id,it] of remote){
      const l=store.find(x=>x.id===id);
      if(!l){store.push(await pullJson(it));continue}
      if(editing(l))continue;
      if(l.etag!==it.eTag){
        const r=await pullJson(it);
        if((r.updated||0)>(l.updated||0)){store[store.indexOf(l)]=r}
        else{await ensurePdf(l);await pushJson(l)}
      }else if(needsJson(l)){await ensurePdf(l);await pushJson(l)}
    }
    // Gerät -> Server, und von anderen gelöschte Begehungen entfernen
    for(const l of store.slice()){
      if(remote.has(l.id)||editing(l))continue;
      if(l.etag&&!needsJson(l)){store.splice(store.indexOf(l),1);continue}
      await ensurePdf(l);await pushJson(l)}
    for(const l of store){if(editing(l))continue;if(needsPdf(l))await pushPdf(l)}
    if(!folderUrl){try{const f=await G(`/drives/${driveId}/root:/${enc(MS.folder)}?$select=webUrl`,{allow404:true});if(f&&f.webUrl){folderUrl=f.webUrl;localStorage.setItem('findeis-begehungen-url',folderUrl)}}catch(e){}}
    persist();lastSync=Date.now();
    if(view==='list')renderList();
  }catch(e){lastErr=niceErr(e);persist()}
  finally{syncing=false;updateSyncUI()}
}
async function ensurePdf(l){if(needsPdf(l))await pushPdf(l)}
async function uploadNow(d){
  if(!account)return 'nologin';
  if(!navigator.onLine)return 'offline';
  forceId=d.id;clearTimeout(syncT);
  try{while(syncing)await new Promise(r=>setTimeout(r,300));await sync()}finally{forceId=null}
  return lastErr?'error':(needsPdf(d)||needsJson(d))?'pending':'ok'}
function scheduleSync(ms=1500){clearTimeout(syncT);if(!account)return;syncT=setTimeout(sync,ms)}

/* ---------- Anzeige ---------- */
function updateSyncUI(){
  const b=document.getElementById('btnSync');if(!b)return;
  updateGate();
  b.hidden=false;b.classList.toggle('primary',!!(account&&needLogin&&navigator.onLine));
  const n=pendingCount();
  if(!msalApp){b.hidden=true}
  else if(!account){b.textContent='Mit Microsoft anmelden';b.onclick=login}
  else if(needLogin&&navigator.onLine){b.textContent='Neu anmelden';b.title=EXPIRED;b.onclick=relogin}
  else{b.onclick=()=>{if(!navigator.onLine)toast('Kein Netz. Die Begehungen bleiben auf dem Gerät.');else sync()};
    b.textContent=syncing?'Synchronisiere …':lastErr?'Sync-Fehler':!navigator.onLine?(n?`Offline · ${n} offen`:'Offline'):n?`${n} nicht synchronisiert`:'Synchronisiert ✓';
    b.title=lastErr||(lastSync?'Zuletzt '+new Date(lastSync).toLocaleTimeString('de-DE',{hour:'2-digit',minute:'2-digit'}):'')}
  const h=document.getElementById('listHint');
  if(h&&account){h.innerHTML=(lastErr?`<b style="color:var(--bad)">${esc(lastErr)}</b><br>`:'')+`Angemeldet als ${esc(account.name||account.username)}.${folderUrl?` <a href="${esc(folderUrl)}" target="_blank" rel="noopener" style="color:var(--muted)">Ordner in SharePoint öffnen</a>.`:''} <a href="#" id="lnkOut" style="color:var(--muted)">Abmelden</a>`;
    const o=document.getElementById('lnkOut');if(o)o.onclick=e=>{e.preventDefault();logout()}}
}
/* Ohne einmalige Anmeldung bleibt die App gesperrt. Ein gemerktes Konto genügt auch ohne Netz. */
function updateGate(){
  document.body.classList.toggle('locked',!account);
  if(account)return;
  const g=document.getElementById('gateBtn'),m=document.getElementById('gateMsg');
  g.hidden=!msalApp;g.onclick=login;
  m.textContent=!msalApp?'Die Anmeldung konnte nicht geladen werden. Bitte die App über die Internetadresse öffnen und neu starten.'
    :!navigator.onLine?'Für die erste Anmeldung wird Internet benötigt.'
    :(lastErr?lastErr+' ':'')+'Bitte melde dich mit deinem Findeis-Microsoft-Konto an. Danach funktioniert die App auch ohne Netz.'}
window.addEventListener('online',()=>{updateSyncUI();scheduleSync(800)});
window.addEventListener('offline',updateSyncUI);
document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible')scheduleSync(800)});
(async()=>{if(window.self!==window.top&&/[#&](code|error)=/.test(location.hash))return; // verstecktes Anmeldefenster von Microsoft
  try{await msInit()}catch(e){msalApp=null}updateSyncUI();if(lastErr)toast(lastErr);scheduleSync(500)})();
