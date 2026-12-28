/* OneDrive Personal workbook sync via Microsoft Graph file content APIs.
   Uses a dedicated workbook so unrelated sheets and formatting are never overwritten. */
(() => {
  const CONFIG_KEY = 'consultas-onedrive-config-v1';
  const DEFAULT_CLIENT_ID = '83b5435a-bf08-41bd-87a6-e22de36e2c7a';
  const LEGACY_FILE_NAME = 'Agenda-Consultas.xlsx';
  const FILE_NAME = LEGACY_FILE_NAME;
  const YEAR_PREFIX = 'Agenda-Consultas-';
  const MONTH_PREFIX = 'Agenda-Consultas-';
  const MIGRATION_MARKER = 'Agenda-Consultas-migracao-anual-v3.txt';
  const PDC_CONFIG_FILE = 'Agenda-Consultas-PDC.json';
  const YEAR_ETAGS_KEY = 'consultas-onedrive-year-etags-v3';
  const YEAR_VERSIONS_KEY = 'consultas-onedrive-year-versions-v3';
  const AUTHORITY = 'https://login.microsoftonline.com/consumers';
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const SCOPES = ['User.Read', 'Files.ReadWrite.AppFolder'];
  let annualMigrationMode = false, loadedYears = new Set(), availableYears = new Set();
  let msalApp = null, msalClientId = '', account = null, appFolderId = '', dirty = localStorage.getItem('consultas-onedrive-dirty-v2')==='1', syncing = false, timer = 0, yearEtags = {}, yearVersions = {}, changeVersion = 0, pendingUpload = false, syncPromise = null;
  let pdcSyncPromise = null, pdcSyncPending = false, pdcSyncTimer = 0;
  let xlsxWorker=null,xlsxWorkerSequence=0;const xlsxWorkerJobs=new Map();
  function xlsxTask(action,payload){return new Promise((resolve,reject)=>{if(!window.Worker){reject(new Error('Web Worker indisponível'));return}try{if(!xlsxWorker){xlsxWorker=new Worker(new URL('./xlsx-worker.js',window.location.href));xlsxWorker.onmessage=event=>{const job=xlsxWorkerJobs.get(event.data?.id);if(!job)return;xlsxWorkerJobs.delete(event.data.id);if(event.data.error)job.reject(new Error(event.data.error));else job.resolve(event.data)};xlsxWorker.onerror=event=>{const error=new Error(event.message||'Falha no processamento Excel em segundo plano.');for(const job of xlsxWorkerJobs.values())job.reject(error);xlsxWorkerJobs.clear();xlsxWorker?.terminate();xlsxWorker=null};xlsxWorker.onmessageerror=()=>{const error=new Error('Falha ao receber dados do processamento Excel.');for(const job of xlsxWorkerJobs.values())job.reject(error);xlsxWorkerJobs.clear();xlsxWorker?.terminate();xlsxWorker=null}}const id=++xlsxWorkerSequence;xlsxWorkerJobs.set(id,{resolve,reject});xlsxWorker.postMessage({id,action,...payload})}catch(error){reject(error)}})}
  async function makeWorkbookAsync(data){try{const result=await xlsxTask('write',{data});return new Uint8Array(result.buffer)}catch(error){if(data.items.length+data.archived.length>1000)throw new Error('A sincronização Excel em segundo plano falhou; os dados continuam guardados neste dispositivo. '+error.message);return makeWorkbook(data)}}
  try { yearEtags = JSON.parse(localStorage.getItem(YEAR_ETAGS_KEY) || '{}'); } catch { yearEtags = {}; }
  try { yearVersions = JSON.parse(localStorage.getItem(YEAR_VERSIONS_KEY) || '{}'); } catch { yearVersions = {}; }

  const css = document.createElement('style');
  css.textContent = `#onedrive-open{border:1px solid var(--line);border-radius:99px;background:var(--paper);color:var(--ink);padding:8px 11px;font-size:12px;white-space:nowrap;display:inline-flex;align-items:center;gap:7px}.od-indicator{width:8px;height:8px;border-radius:50%;background:#d4953e;display:inline-block}.od-indicator[data-connected=true]{background:#35a374;box-shadow:0 0 0 3px #35a37426}#onedrive-dialog{width:min(560px,calc(100% - 28px));border:0;border-radius:16px;padding:0;box-shadow:0 25px 90px #15244040;color:var(--ink)}#onedrive-dialog::backdrop{background:#17233880;backdrop-filter:blur(2px)}#onedrive-dialog .od-head{padding:18px 22px 14px;border-bottom:1px solid var(--line);display:flex;justify-content:space-between;align-items:center}#onedrive-dialog h3{margin:0;font-size:18px}#onedrive-dialog .od-body{padding:18px 22px 22px;display:grid;gap:12px}#onedrive-dialog label{display:grid;gap:5px;color:#a6b5ca;font-size:11px;font-weight:650}#onedrive-dialog input{height:40px;border:1px solid var(--line);border-radius:8px;padding:0 10px;color:#354158;background:#fff}#onedrive-dialog .od-actions{display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap}#onedrive-dialog .od-status{min-height:20px;margin:0;color:#a6b5ca;font-size:12px}#onedrive-dialog .od-help{font-size:12px;line-height:1.5;color:#a6b5ca;margin:0}#onedrive-dialog button{cursor:pointer}#onedrive-dialog .od-primary{border:0;border-radius:8px;padding:8px 12px;background:var(--blue);color:#fff;font-weight:650}#onedrive-dialog .od-secondary{border:1px solid var(--line);border-radius:8px;padding:8px 12px;background:#111f33;color:#d5deeb}`;
  document.head.append(css);
  const button = document.createElement('button');
  button.type = 'button'; button.id = 'onedrive-open'; button.innerHTML = '<span class="od-indicator"></span>OneDrive'; function setConnectionIndicator(connected){const dot=button.querySelector('.od-indicator');dot.dataset.connected=connected?'true':'false';button.title=connected?'Sessão iniciada'+(account?.username?' · '+account.username:''):'Sessão Microsoft não iniciada';button.setAttribute('aria-label',button.title)} setConnectionIndicator(false);
  document.querySelector('.header-right')?.prepend(button);
  const legacySyncPill = document.querySelector('.header-right .sync-pill');
  if(legacySyncPill) legacySyncPill.style.setProperty('display','none','important');
  const dialog = document.createElement('dialog');
  dialog.id = 'onedrive-dialog';
  dialog.innerHTML = '<div class="od-head"><div><h3>Agenda no OneDrive</h3><div style="font-size:11px;color:#758198">Ficheiros por ano: Agenda-Consultas-AAAA.json</div></div><button class="close" type="button" id="od-close" aria-label="Fechar">×</button></div><div class="od-body"><p class="od-help">Inicia sessão na tua conta Microsoft pessoal. A aplicação usa um livro Excel por ano, com as folhas Consultas e Arquivo. Os restantes anos são carregados quando consultados.</p><label>ID da aplicação Microsoft (Client ID)<input id="od-client-id" autocomplete="off" placeholder="ID da aplicação registada no Microsoft Entra"></label><div class="od-actions"><button class="od-secondary" id="od-export" type="button">Exportar cópia JSON</button><button class="od-secondary" id="od-import-open" type="button">Importar cópia JSON</button><input id="od-import-file" type="file" accept="application/json,.json" hidden><button class="od-secondary" id="od-signout" type="button" hidden>Terminar sessão</button><button class="od-secondary" id="od-login" type="button">Iniciar sessão</button></div><p id="od-status" class="od-status" role="status">Ainda não ligado.</p></div>';
  document.body.append(dialog);
  const $ = selector => dialog.querySelector(selector);
  const status = text => { $('#od-status').textContent = text; button.title = text; button.setAttribute('aria-label', 'OneDrive: ' + text); const dot = button.querySelector('.od-indicator'); if(dot) dot.dataset.connected = /^Sincronizado com OneDrive|^Guardado no OneDrive/i.test(text) ? 'true' : 'false'; };
  let reconnectNotified=false;
  function reconnectPrompt(){setConnectionIndicator(false);status('Sessão OneDrive desligada. Cópia local possivelmente desatualizada.');if(!reconnectNotified&&!document.hidden){reconnectNotified=true;if(!dialog.open)dialog.showModal()}}
  function loginRequired(){const e=new Error('Inicia sessão no OneDrive.');e.name='OneDriveLoginRequired';return e;}
  function reportError(error){if(error.name==='OneDriveLoginRequired'||error.status===401){reconnectPrompt();return}status('OneDrive não atualizado. Cópia local: '+error.message)}
  const config = () => { try { return JSON.parse(localStorage.getItem(CONFIG_KEY) || '{}'); } catch { return {}; } };
  $('#od-client-id').value = config().clientId || DEFAULT_CLIENT_ID;

  function loadScript(src, globalName) {
    if (window[globalName]) return Promise.resolve();
    return new Promise((resolve, reject) => {
      const script = document.createElement('script'); script.src = src; script.onload = resolve;
      script.onerror = () => reject(new Error('Não foi possível carregar uma biblioteca necessária. Verifica a ligação à Internet.'));
      document.head.append(script);
    });
  }
  async function initialize() {
    const clientId = $('#od-client-id').value.trim();
    if (!clientId) throw new Error('Indica o Client ID da aplicação Microsoft.');
    localStorage.setItem(CONFIG_KEY, JSON.stringify({ clientId }));
    if (msalApp && msalClientId === clientId) return account;
    await loadScript('https://alcdn.msauth.net/browser/2.35.0/js/msal-browser.min.js', 'msal');
    msalApp = new msal.PublicClientApplication({ auth: { clientId, authority: AUTHORITY, redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' } });
    msalClientId = clientId;
    account = msalApp.getAllAccounts()[0] || null; setConnectionIndicator(!!account);
    return account;
  }
  async function accessToken(interactive = false) {
    if (!msalApp) await initialize();
    if (interactive && !account) {
      const login = await msalApp.loginPopup({ scopes: SCOPES, prompt: 'select_account' });
      account = login.account; setConnectionIndicator(true);
      if (login.accessToken) return login.accessToken;
      throw new Error('Sessão iniciada. Clica novamente em “Sincronizar agora” para autorizar o acesso ao Excel.');
    }
    if (!account) throw loginRequired();
    try { return (await msalApp.acquireTokenSilent({ account, scopes: SCOPES })).accessToken; }
    catch (error) {
      if (interactive) return (await msalApp.acquireTokenPopup({ account, scopes: SCOPES })).accessToken;
      if (error.errorCode === 'interaction_required' || error.errorCode === 'consent_required' || error.errorCode === 'login_required' || error.name === 'InteractionRequiredAuthError' || error.errorCode === 'no_account_error') {
        throw loginRequired();
      }
      throw error;
    }
  }
  async function graph(path, options = {}, interactive = false) {
    const token = await accessToken(interactive);
    const response = await fetch(GRAPH + path, { cache: 'no-store', ...options, headers: { Authorization: 'Bearer ' + token, ...(options.body ? { 'Content-Type': 'application/octet-stream' } : {}), ...options.headers } });
    if (!response.ok) { const body = await response.json().catch(() => ({})); const error = new Error(body.error?.message || `Microsoft Graph respondeu ${response.status}.`); error.status = response.status; throw error; }
    return response;
  }
  async function getAppFolder(interactive = false) {
    if (appFolderId) return appFolderId;
    const response = await graph('/me/drive/special/approot', {}, interactive);
    const folder = await response.json(); appFolderId = folder.id; return appFolderId;
  }
  function rowsToRecords(sheet, archivedSheet = false) {
    if (!sheet) return [];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    const map = { 'ID':'id','Data':'date','Hora':'time','Cliente':'client','PDC':'code','R':'r','NIF':'nif','Quer recibo':'wantsReceipt','Quer envio':'wantsEmail','Recibo emitido':'receiptIssued','Recibo enviado':'receiptSent','Tipo':'t','Número':'n','Plano':'p','Pago':'value','Falta':'due','Estado':'status','Notas':'note','Alteração das notas':'noteUpdated','Duração (min)':'duration','Arquivado em':'archivedAt' };
    return rows.map(row => {
      const record = {};
      for (const [label, key] of Object.entries(map)) if (label in row) record[key] = row[label];
      for (const key of ['wantsReceipt','wantsEmail','receiptIssued','receiptSent']) record[key] = record[key] === true || String(record[key]).toLocaleLowerCase('pt-PT') === 'sim' || record[key] === 1;
      const state = String(record.status || '').toLocaleLowerCase('pt-PT');
      record.status = state.includes('realizada') ? 'done' : state.includes('faltou') ? 'missed' : state === 'done' || state === 'missed' ? state : 'pending';
      if (typeof record.value === 'string') record.value = Number(record.value.replace(',', '.')) || 0;
      if (typeof record.due === 'string') record.due = Number(record.due.replace(',', '.')) || 0;
      if (!record.id) record.id = crypto.randomUUID();
      if (record.date instanceof Date) record.date = record.date.toISOString().slice(0, 10);
      if (typeof record.date === 'number') { const d = XLSX.SSF.parse_date_code(record.date); record.date = `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`; }
      if (record.time instanceof Date) record.time = record.time.toTimeString().slice(0,5);
      if (archivedSheet && !record.archivedAt) record.archivedAt = new Date().toISOString();
      return record;
    });
  }
  function recordsToSheet(records, isArchive = false) {
    const headers = ['ID','Data','Hora','Cliente','PDC','R','NIF','Quer recibo','Quer envio','Recibo emitido','Recibo enviado','Tipo','Número','Plano','Pago','Falta','Estado','Notas','Alteração das notas','Duração (min)', ...(isArchive ? ['Arquivado em'] : [])];
    const statusNames = { done: 'Realizada', missed: 'Faltou', pending: 'Por iniciar' };
    const fields = ['id','date','time','client','code','r','nif','wantsReceipt','wantsEmail','receiptIssued','receiptSent','t','n','p','value','due','status','note','noteUpdated','duration', ...(isArchive ? ['archivedAt'] : [])];
    const aoa = [headers, ...records.map(record => fields.map(key => {
      const value = record[key];
      if (key === 'status') return statusNames[value] || value || 'Por iniciar';
      if (['wantsReceipt','wantsEmail','receiptIssued','receiptSent'].includes(key)) return value ? 'Sim' : 'Não';
      return value ?? '';
    }))];
    const sheet = XLSX.utils.aoa_to_sheet(aoa); sheet['!cols'] = headers.map(h => ({ wch: Math.max(12, Math.min(32, h.length + 3)) }));
    return sheet;
  }
  function makeWorkbook(data = window.AgendaWorkbookBridge.getData()) {
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, recordsToSheet(data.items), 'Consultas');
    XLSX.utils.book_append_sheet(workbook, recordsToSheet(data.archived, true), 'Arquivo');
    return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
  }
  async function getDriveItem(interactive = false) {
    const parentId = await getAppFolder(interactive);
    const select = encodeURIComponent('id,name,eTag,webUrl');
    const response = await graph(`/me/drive/items/${parentId}:/${encodeURIComponent(FILE_NAME)}?$select=${select}`, {}, interactive);
    return response.json();
  }
  async function listAppFiles(interactive = false) { const parentId=await getAppFolder(interactive),select=encodeURIComponent('id,name,eTag,webUrl');let path='/me/drive/items/'+encodeURIComponent(parentId)+'/children?$select='+select+'&$top=200',all=[];while(path){const response=await graph(path,{},interactive),result=await response.json();all.push(...(result.value||[]));const next=result['@odata.nextLink'];if(!next)path='';else{const url=new URL(next);path=url.pathname.replace(/^\/v1\.0/,'')+url.search}}return all; }
  const stablePdcState = state => JSON.stringify(Object.fromEntries(Object.entries(state||{}).sort(([a],[b])=>a.localeCompare(b))));
  function mergePdcStates(local, remote) {
    const merged={...(remote||{})};
    for(const [code,value] of Object.entries(local||{})){
      const existing=merged[code];
      if(!existing||String(value.updatedAt||'')>String(existing.updatedAt||''))merged[code]=value;
    }
    return merged;
  }
  async function syncPdcConfigOnce(interactive=false) {
    for(let attempt=0;attempt<3;attempt++){
      const files=await listAppFiles(interactive),file=files.find(item=>item.name===PDC_CONFIG_FILE),folder=await getAppFolder(interactive);
      let remote={};
      if(file){
        const meta=await graph('/me/drive/items/'+encodeURIComponent(file.id)+'?select=id,@microsoft.graph.downloadUrl',{},interactive),info=await meta.json(),url=info['@microsoft.graph.downloadUrl'];
        if(!url)throw new Error('O OneDrive não devolveu o endereço temporário do ficheiro de PDC.');
        const response=await fetch(url);if(!response.ok)throw new Error('Não foi possível carregar a lista de PDC do OneDrive.');
        const payload=await response.json();if(payload.format==='consultas-pdc-config'&&payload.states&&typeof payload.states==='object')remote=payload.states;
      }
      const local=window.AgendaWorkbookBridge.getPdcState?.()||{},merged=mergePdcStates(local,remote);
      window.AgendaWorkbookBridge.setPdcState?.(merged);const resolved=window.AgendaWorkbookBridge.getPdcState?.()||merged;
      if(stablePdcState(resolved)===stablePdcState(remote))return;
      const payload=new TextEncoder().encode(JSON.stringify({format:'consultas-pdc-config',version:1,updatedAt:new Date().toISOString(),states:resolved}));
      try{
        const response=await graph('/me/drive/items/'+encodeURIComponent(folder)+':/'+encodeURIComponent(PDC_CONFIG_FILE)+':/content',{method:'PUT',body:payload,...(file?.eTag?{headers:{'If-Match':file.eTag}}:{})},interactive);
        await response.json();return;
      }catch(error){if(error.status!==412||attempt===2)throw error;}
    }
  }
  async function syncPdcConfig(interactive=false) {
    if(pdcSyncPromise){pdcSyncPending=true;return pdcSyncPromise;}
    pdcSyncPromise=(async()=>{let again;do{pdcSyncPending=false;await syncPdcConfigOnce(interactive);again=pdcSyncPending}while(again)})();
    try{return await pdcSyncPromise}finally{pdcSyncPromise=null;}
  }
  function schedulePdcConfigSync(){if(!account)return;clearTimeout(pdcSyncTimer);pdcSyncTimer=setTimeout(()=>syncPdcConfig().catch(error=>{console.error(error);status('Não sincronizado: '+error.message)}),450);}
  async function readWorkbook(item, interactive = false) { const metadataResponse=await graph('/me/drive/items/'+encodeURIComponent(item.id)+'?select=id,@microsoft.graph.downloadUrl',{},interactive),info=await metadataResponse.json(),url=info['@microsoft.graph.downloadUrl'];if(!url)throw new Error('O OneDrive não devolveu o endereço temporário de transferência do Excel.');const response=await fetch(url);if(!response.ok)throw new Error('Não foi possível descarregar o Excel do OneDrive.');const bytes=await response.arrayBuffer();try{const parsed=await xlsxTask('read',{bytes,name:item.name});return {items:parsed.items,archived:parsed.archived,eTag:item.eTag||''}}catch(error){await loadScript('https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js','XLSX');const workbook=XLSX.read(bytes,{type:'array',cellDates:true});if(!workbook.Sheets.Consultas)throw new Error('O livro '+item.name+' não tem a folha “Consultas”.');return {items:rowsToRecords(workbook.Sheets.Consultas),archived:rowsToRecords(workbook.Sheets.Arquivo,true),eTag:item.eTag||''}} }
  function monthFromFilename(name) { const match=/^Agenda-Consultas-(\d{4})-(0[1-9]|1[0-2])\.xlsx$/i.exec(String(name||''));return match?match[1]+'-'+match[2]:''; }
  function yearFromFilename(name){return /^Agenda-Consultas-(\d{4})\.(?:xlsx|json)$/i.exec(String(name||''))?.[1]||'';}
  function annualFilename(year){return YEAR_PREFIX+year+'.json';}
  const isJson=item=>/\.json$/i.test(item?.name||'');
  function annualFiles(files){const years=new Map();for(const f of files){const y=yearFromFilename(f.name);if(y&&(!years.has(y)||isJson(f)))years.set(y,f)}return years;}
  async function readYearFile(item,interactive=false){
    if(!isJson(item))return readWorkbook(item,interactive);
    const metadata=await graph('/me/drive/items/'+encodeURIComponent(item.id)+'?select=id,eTag,@microsoft.graph.downloadUrl',{},interactive);
    const info=await metadata.json(),url=info['@microsoft.graph.downloadUrl'],year=yearFromFilename(item.name);
    if(!url)throw new Error('O OneDrive não devolveu a ligação de transferência.');
    const response=await fetch(url,{cache:'no-store'});if(!response.ok)throw new Error('Não foi possível descarregar o JSON.');
    const data=await response.json(),valid=rows=>Array.isArray(rows)&&rows.every(r=>typeof r?.id==='string'&&r.id&&typeof r.date==='string'&&r.date.startsWith(year+'-'))&&rows.length===new Set(rows.map(r=>r.id)).size;
    if(data?.format!=='peartree-appointments'||data.version!==1||data.year!==year||!valid(data.items)||!valid(data.archived))throw new Error('JSON do OneDrive inválido. Nenhum dado foi substituído.');
    return {items:data.items,archived:data.archived,eTag:info.eTag||item.eTag||''};
  }
  function partitionByYear(records,years) { const grouped=new Map([...years].map(y=>[y,[]]));for(const x of records){const year=String(x.date||'').slice(0,4);if(/^\d{4}$/.test(year)){if(!grouped.has(year))grouped.set(year,[]);grouped.get(year).push(x)}}return grouped; }
  function annualSignature(items,archived) { const stable=records=>[...records].sort((a,b)=>String(a.id||'').localeCompare(String(b.id||'')));return JSON.stringify([stable(items),stable(archived)]); }
  function rememberYearState(){localStorage.setItem(YEAR_ETAGS_KEY,JSON.stringify(yearEtags));localStorage.setItem(YEAR_VERSIONS_KEY,JSON.stringify(yearVersions))}
  async function writeMigrationMarker(interactive=false){const parentId=await getAppFolder(interactive),body=new TextEncoder().encode('Consultas organizadas por ano. Os ficheiros anteriores foram mantidos como cópia.');await graph('/me/drive/items/'+encodeURIComponent(parentId)+':/'+encodeURIComponent(MIGRATION_MARKER)+':/content',{method:'PUT',body},interactive)}
  async function downloadWorkbook(item, interactive = false) {
    const metadataResponse = await graph(`/me/drive/items/${encodeURIComponent(item.id)}?select=id,@microsoft.graph.downloadUrl`, {}, interactive);
    const downloadInfo = await metadataResponse.json();
    const url = downloadInfo['@microsoft.graph.downloadUrl'];
    if (!url) throw new Error('O OneDrive não devolveu o endereço temporário de transferência do Excel.');
    const response = await fetch(url); if (!response.ok) throw new Error('Não foi possível descarregar o Excel do OneDrive.');
    const bytes = await response.arrayBuffer(), workbook = XLSX.read(bytes, { type: 'array', cellDates: true });
    const nextItems = rowsToRecords(workbook.Sheets.Consultas), nextArchive = rowsToRecords(workbook.Sheets.Arquivo, true);
    if (!workbook.Sheets.Consultas) throw new Error('O livro não tem uma folha “Consultas” criada pela aplicação.');
    window.AgendaWorkbookBridge.setData(nextItems, nextArchive);
    etag = item.eTag || ''; dirty = false;
  }
  const recordSignature = record => JSON.stringify(record, Object.keys(record || {}).sort());
  function mergeRecords(localRecords, remoteRecords, preferLocal = false) {
    const localById = new Map(localRecords.map(record => [record.id, record]));
    const remoteById = new Map(remoteRecords.map(record => [record.id, record]));
    const merged = new Map(remoteById);
    const conflicts = [];
    for (const [id, local] of localById) {
      const remote = remoteById.get(id);
      if (!remote || recordSignature(local) === recordSignature(remote)) merged.set(id, local);
      else { conflicts.push({ id, local, remote }); if (preferLocal) merged.set(id, local); }
    }
    return { records: [...merged.values()], conflicts };
  }
  function useLocalForConflicts(year, conflicts) {
    const labels = conflicts.map(({ local, remote }) => {
      const record = local || remote;
      return `• ${record.client || 'Cliente'} — ${record.date || ''} ${record.time || ''}`;
    }).join('\n');
    return confirm(`A mesma consulta foi alterada neste dispositivo e no OneDrive (${year}).\n\n${labels}\n\nOK: manter a versão deste dispositivo.\nCancelar: manter a versão do OneDrive.`);
  }
  async function uploadSnapshot(interactive=false) {
    const folder=await getAppFolder(interactive),files=await listAppFiles(interactive),remoteYears=annualFiles(files);
    let data=JSON.parse(JSON.stringify(window.AgendaWorkbookBridge.getData()));const years=new Set([...remoteYears.keys(),...data.items.map(x=>String(x.date||'').slice(0,4)),...data.archived.map(x=>String(x.date||'').slice(0,4))].filter(y=>/^\d{4}$/.test(y)));
    for(const year of [...years].sort()){
      if(!loadedYears.has(year))continue;
      const filename=annualFilename(year),existing=remoteYears.get(year);let items=partitionByYear(data.items,new Set([year])).get(year)||[],archive=partitionByYear(data.archived,new Set([year])).get(year)||[],signature=annualSignature(items,archive);
      const remoteChanged=!!existing&&(!existing.eTag||!yearEtags[year]||existing.eTag!==yearEtags[year]);
      if(isJson(existing)&&!remoteChanged&&yearVersions[year]===signature)continue;
      if(existing&&remoteChanged){
        const remote=await readYearFile(existing,interactive),base=yearVersions[year]?JSON.parse(yearVersions[year]):null;
        if(!base&&isJson(existing))throw new Error('Existe uma versão JSON no OneDrive sem uma base comum. Exporta a cópia local antes de resolver.');
        const combine=(initial,local,cloud)=>base?mergeLocalChangesDuringLoad(initial,local,cloud,'agenda'):mergeRecords(local,cloud);
        const first=combine(base?.[0],items,remote.items),second=combine(base?.[1],archive,remote.archived),conflicts=[...first.conflicts,...second.conflicts],keepLocal=conflicts.length?(annualMigrationMode?false:useLocalForConflicts(year,conflicts)):true;
        data=window.AgendaWorkbookBridge.getData();const latestItems=partitionByYear(data.items,new Set([year])).get(year)||[],latestArchive=partitionByYear(data.archived,new Set([year])).get(year)||[],finalItems=combine(base?.[0],latestItems,remote.items),finalArchive=combine(base?.[1],latestArchive,remote.archived);
        if(!keepLocal)for(const merged of [finalItems,finalArchive]){const rows=new Map(merged.records.map(r=>[r.id,r]));for(const c of merged.conflicts){if(c.remote)rows.set(c.id,c.remote);else rows.delete(c.id)}merged.records=[...rows.values()];}
        const replaceYear=(records,replacement)=>[...records.filter(record=>String(record.date||'').slice(0,4)!==year),...replacement];
        window.AgendaWorkbookBridge.setData(replaceYear(data.items,finalItems.records),replaceYear(data.archived,finalArchive.records));
        yearEtags[year]=remote.eTag||existing.eTag||'';yearVersions[year]=annualSignature(remote.items,remote.archived);
        data=window.AgendaWorkbookBridge.getData();items=partitionByYear(data.items,new Set([year])).get(year)||[];archive=partitionByYear(data.archived,new Set([year])).get(year)||[];signature=annualSignature(items,archive);
        if(isJson(existing)&&signature===yearVersions[year])continue;
      }
      const bytes=new TextEncoder().encode(JSON.stringify({format:'peartree-appointments',version:1,year,items,archived:archive}));
      if(isJson(existing)&&!yearEtags[year])throw new Error('A versão do OneDrive não foi confirmada.');
      const target=isJson(existing)?'/me/drive/items/'+encodeURIComponent(existing.id)+'/content':'/me/drive/items/'+encodeURIComponent(folder)+':/'+encodeURIComponent(filename)+':/content?@microsoft.graph.conflictBehavior=fail';
      const response=await graph(target,{method:'PUT',body:bytes,headers:{'Content-Type':'application/json',...(isJson(existing)?{'If-Match':yearEtags[year]}:{'If-None-Match':'*'})}},interactive),saved=await response.json();
      yearEtags[year]=saved.eTag||'';yearVersions[year]=signature;
    }
    rememberYearState();
  }
  async function uploadSnapshotWithRetry(interactive=false) {
    for (let attempt = 0; attempt < 3; attempt++) {
      try { return await uploadSnapshot(interactive); }
      catch (error) { if (![409,412].includes(error.status) || attempt === 2) throw error; }
    }
  }
  async function uploadWorkbook(interactive=false) {
    if(syncPromise){pendingUpload=true;return syncPromise}
    syncing=true;syncPromise=(async()=>{try{let repeat;do{pendingUpload=false;const version=changeVersion;status('A sincronizar consultas…');await uploadSnapshotWithRetry(interactive);if(version!==changeVersion){dirty=true;pendingUpload=true}else{dirty=false;localStorage.removeItem('consultas-onedrive-dirty-v2')}repeat=pendingUpload}while(repeat);const years=Object.keys(yearVersions).sort();status('Sincronizado com OneDrive · '+years.length+' ficheiros anuais')}catch(error){dirty=true;throw error}})();
    try{return await syncPromise}finally{syncPromise=null;syncing=false}
  }
  function mergeLocalChangesDuringLoad(beforeRecords,latestRecords,remoteRecords,label) {
    const before=new Map(beforeRecords.map(record=>[record.id,record])),latest=new Map(latestRecords.map(record=>[record.id,record])),remote=new Map(remoteRecords.map(record=>[record.id,record])),merged=new Map(remote),conflicts=[];
    for(const id of new Set([...before.keys(),...latest.keys()])){
      const old=before.get(id),local=latest.get(id),cloud=remote.get(id);
      if((old&&local&&recordSignature(old)===recordSignature(local))||(!old&&!local))continue;
      if(recordSignature(old||{})!==recordSignature(cloud||{})&&recordSignature(local||{})!==recordSignature(cloud||{}))conflicts.push({id,local,remote:cloud,label});
      if(local)merged.set(id,local);else merged.delete(id);
    }
    return {records:[...merged.values()],conflicts};
  }
  function chooseLocalLoadConflicts(conflicts) {
    if(!conflicts.length)return true;
    const list=conflicts.map(({local,remote})=>{const x=local||remote;return `• ${x.client||'Cliente'} — ${x.date||''} ${x.time||''}`}).join('\n');
    return confirm(`Enquanto a aplicação carregava o OneDrive, estas consultas também foram alteradas online:\n\n${list}\n\nOK: manter as alterações deste dispositivo.\nCancelar: manter as versões do OneDrive.`);
  }
  async function performSyncNow(interactive=false) {
    try {
      await initialize();
      if(!account){await accessToken(interactive);$('#od-signout').hidden=false;status('Sessão iniciada. A carregar a agenda do OneDrive…')}
      await syncPdcConfig(interactive);const currentYear=String(new Date().getFullYear());loadedYears.add(currentYear);
      if(dirty){const cache=window.AgendaWorkbookBridge.getData();for(const row of [...cache.items,...cache.archived]){const year=String(row.date||'').slice(0,4);if(/^\d{4}$/.test(year))loadedYears.add(year)}for(const year of Object.keys(yearVersions))loadedYears.add(year);const currentFiles=await listAppFiles(interactive);availableYears=new Set(currentFiles.map(f=>yearFromFilename(f.name)).filter(Boolean));await uploadWorkbook(interactive);return}
      const loadVersion=changeVersion,localAtStart=JSON.parse(JSON.stringify(window.AgendaWorkbookBridge.getData()));
      status('A carregar os ficheiros anuais…');const files=await listAppFiles(interactive),monthly=files.filter(f=>monthFromFilename(f.name)),annual=[...annualFiles(files).values()],legacy=files.find(f=>f.name===LEGACY_FILE_NAME),marker=files.some(f=>f.name===MIGRATION_MARKER);
      if(!monthly.length&&!annual.length&&!legacy){if(!interactive){status('Não encontrei ficheiros da agenda no OneDrive. Verifica a conta Microsoft.');return}const localData=window.AgendaWorkbookBridge.getData();if(!localData.items.length&&!localData.archived.length){status('Não encontrei ficheiros da agenda nesta conta Microsoft. Confirma que iniciaste sessão na conta usada no outro computador.');return}if(!confirm('Não encontrei ficheiros da agenda no OneDrive. Queres criar ficheiros anuais com as consultas deste navegador?'))return;annualMigrationMode=true;dirty=true;changeVersion++;await uploadWorkbook(true);await writeMigrationMarker(true);annualMigrationMode=false;return}
      const mergedItems=new Map(),mergedArchive=new Map(),merge=(target,records)=>{for(const x of records){const key=x.id||JSON.stringify([x.date,x.time,x.client,x.code]);target.set(key,x)}};let sources=[];availableYears=new Set(annual.map(f=>yearFromFilename(f.name)).filter(Boolean));
      if(!marker){if(legacy)sources.push(legacy);sources.push(...annual.sort((a,b)=>yearFromFilename(a.name).localeCompare(yearFromFilename(b.name))));sources.push(...monthly.sort((a,b)=>monthFromFilename(a.name).localeCompare(monthFromFilename(b.name))))}
      else sources=annual.filter(f=>loadedYears.has(yearFromFilename(f.name))).sort((a,b)=>yearFromFilename(a.name).localeCompare(yearFromFilename(b.name)));loadedYears.add(currentYear);
      for(const file of sources){const remote=await readYearFile(file,interactive);merge(mergedItems,remote.items);merge(mergedArchive,remote.archived);const year=yearFromFilename(file.name)||monthFromFilename(file.name).slice(0,4);if(year){loadedYears.add(year);if(yearFromFilename(file.name)){yearEtags[year]=remote.eTag;yearVersions[year]=annualSignature(remote.items,remote.archived)}}}
      const remoteItems=[...mergedItems.values()],remoteArchive=[...mergedArchive.values()],latestLocal=window.AgendaWorkbookBridge.getData(),changedDuringLoad=dirty||changeVersion!==loadVersion;let pdcNeedsWrite=false;
      if(marker){const local=window.AgendaWorkbookBridge.getData();remoteItems.push(...local.items.filter(x=>String(x.date||'').slice(0,4)!==currentYear&&loadedYears.has(String(x.date||'').slice(0,4))&&!sources.some(f=>yearFromFilename(f.name)===String(x.date||'').slice(0,4))));remoteArchive.push(...local.archived.filter(x=>String(x.date||'').slice(0,4)!==currentYear&&loadedYears.has(String(x.date||'').slice(0,4))&&!sources.some(f=>yearFromFilename(f.name)===String(x.date||'').slice(0,4))));if(!sources.some(f=>yearFromFilename(f.name)===currentYear)){remoteItems.push(...local.items.filter(x=>String(x.date||'').slice(0,4)===currentYear));remoteArchive.push(...local.archived.filter(x=>String(x.date||'').slice(0,4)===currentYear))}}
      if(changedDuringLoad){
        const itemMerge=mergeLocalChangesDuringLoad(localAtStart.items,latestLocal.items,remoteItems,'consultas'),archiveMerge=mergeLocalChangesDuringLoad(localAtStart.archived,latestLocal.archived,remoteArchive,'arquivo'),conflicts=[...itemMerge.conflicts,...archiveMerge.conflicts],keepLocal=chooseLocalLoadConflicts(conflicts);
        const selectConflictVersions=(result)=>{if(keepLocal)return result.records;const rows=new Map(result.records.map(x=>[x.id,x]));for(const conflict of result.conflicts){if(conflict.remote)rows.set(conflict.id,conflict.remote);else rows.delete(conflict.id)}return [...rows.values()]};
        pdcNeedsWrite=window.AgendaWorkbookBridge.setData(selectConflictVersions(itemMerge),selectConflictVersions(archiveMerge))||pdcNeedsWrite;dirty=true;localStorage.setItem('consultas-onedrive-dirty-v2','1');
      }else{pdcNeedsWrite=window.AgendaWorkbookBridge.setData(remoteItems,remoteArchive)||false;dirty=false;localStorage.removeItem('consultas-onedrive-dirty-v2');if(pdcNeedsWrite){dirty=true;changeVersion++;localStorage.setItem('consultas-onedrive-dirty-v2','1')}}
      rememberYearState();
      if(changedDuringLoad&&dirty){pendingUpload=false;await uploadWorkbook(interactive)}else if(pdcNeedsWrite&&dirty){pendingUpload=false;await uploadWorkbook(interactive)}
      if(!marker){annualMigrationMode=true;loadedYears=new Set([...loadedYears,...remoteItems.map(x=>String(x.date||'').slice(0,4)),...remoteArchive.map(x=>String(x.date||'').slice(0,4))]);status('A converter para ficheiros anuais. Os ficheiros mensais e antigos ficam preservados…');dirty=true;changeVersion++;await uploadWorkbook(interactive);await writeMigrationMarker(interactive);annualMigrationMode=false;status('Conversão anual concluída. Os ficheiros mensais e antigos foram mantidos como cópia.')}
      else status('Sincronizado com OneDrive · '+(account.username||account.name)+' · ano '+currentYear+' (outros anos ao consultar)');$('#od-signout').hidden=false;
    }catch(error){annualMigrationMode=false;reportError(error)}
  }
  async function ensureYearLoaded(year,interactive=false){year=String(year||'').slice(0,4);if(!/^\d{4}$/.test(year)||loadedYears.has(year))return true;if(!account)return false;const loadVersion=changeVersion,localAtStart=JSON.parse(JSON.stringify(window.AgendaWorkbookBridge.getData())),files=await listAppFiles(interactive);availableYears=new Set(files.map(f=>yearFromFilename(f.name)).filter(Boolean));const file=annualFiles(files).get(year);if(file){const remote=await readYearFile(file,interactive),latest=window.AgendaWorkbookBridge.getData(),beforeItems=localAtStart.items.filter(x=>String(x.date||'').slice(0,4)===year),latestItems=latest.items.filter(x=>String(x.date||'').slice(0,4)===year),beforeArchive=localAtStart.archived.filter(x=>String(x.date||'').slice(0,4)===year),latestArchive=latest.archived.filter(x=>String(x.date||'').slice(0,4)===year),localChanged=annualSignature(beforeItems,beforeArchive)!==annualSignature(latestItems,latestArchive),itemMerge=mergeLocalChangesDuringLoad(beforeItems,latestItems,remote.items,'consultas'),archiveMerge=mergeLocalChangesDuringLoad(beforeArchive,latestArchive,remote.archived,'arquivo');yearEtags[year]=remote.eTag||file.eTag||'';yearVersions[year]=annualSignature(remote.items,remote.archived);loadedYears.add(year);const pdcChanged=window.AgendaWorkbookBridge.setYearData(year,itemMerge.records,archiveMerge.records);if(localChanged||pdcChanged||changeVersion!==loadVersion)scheduleUpload()}else{loadedYears.add(year);const local=window.AgendaWorkbookBridge.getData();if(local.items.some(x=>String(x.date||'').slice(0,4)===year)||local.archived.some(x=>String(x.date||'').slice(0,4)===year))scheduleUpload()}rememberYearState();return true}
  async function ensureAllYearsLoaded(interactive=false){const files=await listAppFiles(interactive);availableYears=new Set(files.map(f=>yearFromFilename(f.name)).filter(Boolean));for(const year of [...availableYears].sort())await ensureYearLoaded(year,interactive);return true}
  window.AgendaOneDriveYears={ensureYearLoaded,ensureAllYearsLoaded,isYearLoaded:year=>loadedYears.has(String(year||'').slice(0,4)),getAvailableYears:()=>[...availableYears]};
  let syncNowPromise=null,syncNowActive=false;
  async function syncNow(interactive=false){
    if(syncNowPromise)return syncNowPromise;
    clearTimeout(timer);
    syncNowActive=true;syncNowPromise=(async()=>{if(syncPromise){try{await syncPromise}catch(error){console.warn('A gravação anterior falhou; será tentada novamente antes de concluir a sincronização.',error)}}return performSyncNow(interactive)})();
    try{return await syncNowPromise}finally{syncNowActive=false;syncNowPromise=null;if(pendingUpload&&dirty){pendingUpload=false;uploadWorkbook().catch(error=>{console.error(error);status('Não sincronizado: '+error.message)})}}
  }
  window.AgendaOneDriveSync={syncNow:(interactive=false)=>syncNow(interactive),isSyncing:()=>syncNowActive||syncing};
  function scheduleUpload() {
    changeVersion++;dirty=true;localStorage.setItem('consultas-onedrive-dirty-v2','1');if(!account){reconnectPrompt();return}if(syncing||syncNowActive)pendingUpload=true;status('Alteração pendente…');clearTimeout(timer);timer=setTimeout(()=>{if(syncNowActive){pendingUpload=true;return}uploadWorkbook().catch(error=>{console.error(error);status('Não sincronizado: '+error.message)})},500);
  }
  button.addEventListener('click', () => dialog.showModal());
  $('#od-close').onclick = () => dialog.close();
  $('#od-login').onclick=async()=>{try{await initialize();await accessToken(true);reconnectNotified=false;setConnectionIndicator(true);$('#od-signout').hidden=false;dialog.close();await syncNow(false)}catch(error){reportError(error)}};

  $('#od-export').onclick = () => {
    const data = window.AgendaWorkbookBridge.getData(), payload = { format: 'consultas-agenda-backup', version: 1, exportedAt: new Date().toISOString(), ...data, pdcState: window.AgendaWorkbookBridge.getPdcState?.()||{} };
    const link = document.createElement('a'); link.href = URL.createObjectURL(new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' }));
    link.download = 'consultas-backup-' + new Date().toISOString().slice(0, 10) + '.json'; link.click(); URL.revokeObjectURL(link.href);
    status('Cópia de segurança JSON descarregada.');
  };
  $('#od-import-open').onclick = () => $('#od-import-file').click();
  $('#od-import-file').onchange = async event => {
    const file = event.target.files?.[0]; if (!file) return;
    try {
      const backup = JSON.parse(await file.text());
      const valid=rows=>Array.isArray(rows)&&rows.every(r=>typeof r?.id==='string'&&r.id&&typeof r.date==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(r.date));
      if(backup.format!=='consultas-agenda-backup'||backup.version!==1||!valid(backup.items)||!valid(backup.archived))throw new Error('Cópia JSON inválida.');
      const ids=[...backup.items,...backup.archived].map(r=>r.id);
      if(new Set(ids).size!==ids.length)throw new Error('A cópia contém IDs repetidos.');
      if(!account){reconnectPrompt();return}
      if(syncNowPromise)await syncNowPromise;if(syncPromise)await syncPromise;
      if([...annualFiles(await listAppFiles(false)).values()].some(isJson))throw new Error('Já existem ficheiros JSON ativos no OneDrive. A importação não os substitui.');
      if(!confirm('Usar esta cópia como ponto de partida? '+backup.items.length+' consultas e '+backup.archived.length+' arquivadas. Os ficheiros Excel originais ficam intactos.'))return;
      window.AgendaWorkbookBridge.setData(backup.items,backup.archived);
      if(backup.pdcState&&typeof backup.pdcState==='object'&&!Array.isArray(backup.pdcState))window.AgendaWorkbookBridge.setPdcState?.(mergePdcStates(window.AgendaWorkbookBridge.getPdcState?.(),backup.pdcState));
      loadedYears=new Set([...backup.items,...backup.archived].map(r=>r.date.slice(0,4)));
      for(const year of loadedYears){delete yearEtags[year];delete yearVersions[year];}
      changeVersion++;dirty=true;localStorage.setItem('consultas-onedrive-dirty-v2','1');
      await syncNow(false);
    } catch (error) { status('Não foi possível importar: ' + error.message); }
    finally { event.target.value = ''; }
  };
  $('#od-signout').onclick = async () => { if (msalApp) await msalApp.logoutPopup({ account }); account = null; appFolderId=''; reconnectNotified=false; setConnectionIndicator(false); status('Sessão terminada. A cópia local permanece neste dispositivo.'); $('#od-signout').hidden = true; };
  window.addEventListener('agenda-data-changed', scheduleUpload);
  window.addEventListener('pdc-config-changed', schedulePdcConfigSync);
  const refresh=()=>{if(!document.hidden){if(account)syncNow(false);else reconnectPrompt()}};
  window.addEventListener('focus',refresh);
  window.addEventListener('online',refresh);
  window.addEventListener('offline',()=>status('Sem ligação. A mostrar a cópia local; alterações ficam pendentes.'));
  document.addEventListener('visibilitychange',refresh);
  window.addEventListener('beforeunload', event => { if (dirty || syncing) { event.preventDefault(); event.returnValue = ''; } });
  setInterval(()=>{if(account&&!document.hidden)syncNow(false)},20000);
  status('A verificar a agenda no OneDrive…');initialize().then(found=>found?syncNow(false):reconnectPrompt()).catch(reportError);
})();
