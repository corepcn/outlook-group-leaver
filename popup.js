const $ = id => document.getElementById(id);
let tabId, found = [], running = false, restoring = true;
const STORE = 'outlookGroupLeaverOptions_v1';
const isAllowedURL = url => /^https:\/\/outlook\.live\.com\//.test(url || '');
async function currentTab(){
  const [tab] = await browser.tabs.query({active:true,currentWindow:true});
  if(!tab || !isAllowedURL(tab.url))throw Error('Switch to the Outlook.com tab first.');
  tabId=tab.id;return tab;
}
async function msg(type,data={}) {await currentTab();return browser.tabs.sendMessage(tabId,{type,...data});}
function status(s){$('status').textContent=s;}
function selectedNames(){return Array.from($('names').querySelectorAll('input[type="checkbox"]:checked')).map(cb=>cb.value);}
function updateSelection(){
  const n=selectedNames().length;
  $('selectedCount').textContent=`${n} of ${found.length} selected`;
  $('selectAll').checked=found.length>0 && n===found.length;
  $('selectAll').indeterminate=n>0&&n<found.length;
  $('start').disabled=running||n===0||!$('ack').checked;
}
let saveChain=Promise.resolve();
function saveOptions(){
  if(restoring)return;
  const options={found:[...found],selected:selectedNames(),ack:$('ack').checked,updatedAt:Date.now()};
  saveChain=saveChain.then(()=>browser.storage.local.set({[STORE]:options})).catch(console.warn);
}
function renderNames(names,selected){
  found=[...names];
  const checked=new Set(selected);
  $('names').replaceChildren(...found.map((n,i)=>{
    const li=document.createElement('li'),label=document.createElement('label');
    const cb=document.createElement('input');cb.type='checkbox';cb.value=n;cb.checked=checked.has(n);cb.id=`group-${i}`;
    cb.addEventListener('change',()=>{updateSelection();saveOptions();});
    const text=document.createElement('span');text.textContent=n;
    label.append(cb,text);li.append(label);return li;
  }));
  $('selection').hidden=!found.length;
  updateSelection();
}
$('selectAll').addEventListener('change',()=>{
  $('names').querySelectorAll('input[type="checkbox"]').forEach(cb=>{cb.checked=$('selectAll').checked;});
  updateSelection();saveOptions();
});
$('scan').onclick=async()=>{
  $('scan').disabled=true;
  try{
    const existing=new Map(found.map(n=>[n,selectedNames().includes(n)]));
    const r=await msg('scan');running=!!r.running;
    // Newly discovered groups are selected by default; keep existing exclusions.
    const selected=r.names.filter(n=>!existing.has(n)||existing.get(n));
    renderNames(r.names,selected);
    saveOptions();
    status(`${found.length} candidate group(s) found. ${r.warning||''}`);
  }catch(e){status(e.message);}finally{$('scan').disabled=false;}
};
$('ack').addEventListener('change',()=>{updateSelection();saveOptions();});
$('start').onclick=async()=>{
  const selected=selectedNames();
  if(!selected.length||!$('ack').checked||!confirm(`Leave the (${selected.length}) checked groups? "Your family" is still excluded from the removal list.`))return;
  try{
    // Flush option save before processing starts.
    await saveChain;
    const r=await msg('start',{selected});status(r.message);
    if(r.started){running=true;updateSelection();}
  }catch(e){status(e.message);}
};
$('stop').onclick=async()=>{try{const r=await msg('stop');status(r.message);}catch(e){status(e.message);}};
async function refreshProgress(){
  try{
    const r=await msg('progress');
    $('processed').textContent=String(r.processed);
    running=!!r.running;
    updateSelection();
    if(r.restored && r.processed>0) $('savedNotice').textContent='Saved progress from previous page session. Re-scan to start a new run; it will not resume automatically.';
    else $('savedNotice').textContent='';
  }catch(_){
    // When Outlook navigates, the content script may briefly be unavailable.
    try{const data=await browser.storage.local.get('outlookGroupLeaverRun_v1');
      const last=data.outlookGroupLeaverRun_v1;
      if(last && Number.isFinite(last.processed)){
        $('processed').textContent=String(last.processed);
        $('savedNotice').textContent='Last saved progress (live connection unavailable).';
      }
    }catch(_){}
  }
}
async function init(){
  try{
    await currentTab();
    const data=await browser.storage.local.get(STORE);
    const saved=data[STORE];
    if(saved && Array.isArray(saved.found)&&Array.isArray(saved.selected)){
      const safe=saved.found.filter(n=>typeof n==='string'&&!['your family','less','more'].includes(n.toLowerCase()));
      renderNames(safe,saved.selected);
      $('ack').checked=!!saved.ack;
      status(`Restored ${safe.length} scanned groups and your checkbox choices. Re-scan if Outlook's list changed.`);
    }
  }catch(e){status(e.message);}
  finally{restoring=false;updateSelection();await refreshProgress();}
}
void init();
setInterval(()=>{if(!restoring)void refreshProgress();},1000);
