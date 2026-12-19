(() => {
  if (window.__outlookGroupLeaverLoaded) return;
  window.__outlookGroupLeaverLoaded = true;
  const KEEP = 'your family';
  const pause = ms => new Promise(r => setTimeout(r, ms));
  const norm = s => (s || '').replace(/\s+/g,' ').trim();
  const lower = s => norm(s).toLocaleLowerCase('en-US');
  const visible = el => !!(el && el.isConnected && el.getClientRects().length && getComputedStyle(el).visibility !== 'hidden');
  const label = el => norm(el?.getAttribute('aria-label') || el?.textContent || el?.getAttribute('title'));
  const all = () => Array.from(document.querySelectorAll('button,a,[role="button"],[role="radio"],[role="menuitem"],input[type="radio"],label,span,div,h1,h2,h3,h4,h5,h6,[role="heading"]'));
  const exact = (text, root=document) => Array.from(root.querySelectorAll('button,a,[role="button"],[role="radio"],[role="menuitem"],label,span,div,h1,h2,h3,h4,h5,h6,[role="heading"]'))
    .filter(el => visible(el) && lower(label(el))===lower(text))
    .sort((a,b)=>a.querySelectorAll('*').length-b.querySelectorAll('*').length);
  const click = el => {if(!el||!visible(el))throw Error('Target no longer visible');el.scrollIntoView({block:'nearest'});el.click();};
  async function until(fn, ms=8000){const end=Math.min(Date.now()+ms,state.deadline || Infinity);while(Date.now()<end){const v=fn();if(v)return v;await pause(Math.min(200,Math.max(1,end-Date.now())));}throw Error('Timed out at: '+(state.step || 'unknown step'));}
  // Only scan the left-hand Groups section, never the message body or Favorites.
  function groupHeading(){return exact('Groups').find(el => {const r=el.getBoundingClientRect();return r.x<310 && r.y>80 && r.width<280;});}
  // Extract each sidebar row as a whole. Outlook often renders the
  // avatar letter as a leaf node while the real name is nested in a wrapper.
  function entries(){
    const heading=groupHeading();if(!heading)return [];
    const h=heading.getBoundingClientRect();
    const excluded=new Set(['groups','favorites','home','new group','discover groups','show more','see all','more','less','show less','collapse','search groups']);
    const result=[],seen=new Set();
    const leaves=all().filter(el=>{
      if(!visible(el)||el.children.length!==0||!norm(el.textContent))return false;
      const r=el.getBoundingClientRect();
      return r.x>=45&&r.x<305&&r.y>h.bottom&&r.height>=10&&r.height<=45;
    });
    for(const leaf of leaves){
      // Walk up to an individual row, not the whole Groups list.
      let row=null, ancestor=leaf;
      for(let i=0;i<6&&ancestor;i++,ancestor=ancestor.parentElement){
        const r=ancestor.getBoundingClientRect();
        if(r.width>345||r.height>56||r.x>310)break;
        if((ancestor.getAttribute('role')==='treeitem'||ancestor.getAttribute('role')==='option'||ancestor.tagName==='A') && r.height>=15){row=ancestor;break;}
        if(r.height>=18&&r.height<=46 && norm(ancestor.textContent).length>norm(leaf.textContent).length && r.width>=95)row=ancestor;
      }
      if(!row)continue;
      const parts=Array.from(row.querySelectorAll('span,div'))
        .filter(el=>visible(el)&&el.children.length===0&&norm(el.textContent))
        .map(el=>({text:norm(el.textContent),x:el.getBoundingClientRect().x}));
      let name='';
      if(parts.length){
        // Select the rightmost text item. Avatar initials are to its left.
        parts.sort((a,b)=>b.x-a.x);
        name=parts[0].text;
      }
      if(!name||name.length===1){
        name=norm(row.getAttribute('aria-label')||row.textContent);
        const first=parts.find(p=>p.text.length===1);
        if(first && name.startsWith(first.text)&&name.length>1)name=norm(name.slice(first.text.length));
      }
      if(!name||name.length>100||excluded.has(lower(name))||lower(name)===KEEP||seen.has(lower(name)))continue;
      // Never classify a lone avatar as an actual group name.
      if(name.length===1 && parts.some(p=>p.text===name && p.x<115))continue;
      seen.add(lower(name));result.push({name,row});
    }
    return result;
  }
  function rows(){return entries().map(e=>e.name).filter(n=>!['more','less','show more','show less'].includes(lower(n)));}
  function moreLink(){
    const heading=groupHeading();if(!heading)return null;
    const hy=heading.getBoundingClientRect().bottom;
    return exact('More').filter(el=>{
      const r=el.getBoundingClientRect();
      return r.x>=40&&r.x<306&&r.y>hy&&r.height>5&&r.height<55;
    })[0] || null;
  }
  async function expandedRows(){
    // Many Outlook.com accounts initially show only nine groups plus More.
    // Expand the sidebar before gathering candidates for either Scan or Start.
    const names=new Map();
    const collect=()=>rows().forEach(n=>{if(lower(n)!==KEEP && lower(n)!=='less' && lower(n)!=='more')names.set(lower(n),n);});
    let clicks=0, stalled=0;
    collect();
    for(let attempt=0;attempt<100;attempt++){
      const more=moreLink();
      if(!more)break;
      const before=names.size;
      step('expanding Groups using More ('+(clicks+1)+')');
      click(more.closest('button,a,[role="button"]') || more);
      clicks++;
      await pause(650);
      collect();
      if(names.size===before){
        await pause(650);collect();
        if(names.size===before && ++stalled>=2)break;
      }else stalled=0;
    }
    return {names:Array.from(names.values()),clicks,moreRemaining:!!moreLink()};
  }
  function groupNode(name){return entries().find(e=>lower(e.name)===lower(name))?.row || null;}
  function actionable(el){return el?.closest('button,[role="button"],[role="treeitem"],[role="option"],a') || el?.parentElement;}
  async function control(text, timeout=7000) {return until(()=>exact(text).find(el=>visible(el)),timeout);}
  function gear(){
    const buttons=Array.from(document.querySelectorAll('button,[role="button"]')).filter(visible);
    // Restrict candidates to the *selected group* card. The general Outlook
    // toolbar has a different Settings control and must never be clicked.
    const heading=exact(state.current).find(el=>el.getBoundingClientRect().x>300);
    if(!heading)return null;
    const h=heading.getBoundingClientRect();
    const vicinity=buttons.filter(el=>{
      const r=el.getBoundingClientRect();
      return r.x>h.x && r.y>=h.y-10 && r.y<h.y+120 && r.width>=18 && r.width<=65;
    });
    const specific=vicinity.find(el=>/group settings/i.test([el.getAttribute('aria-label'),el.getAttribute('title')].join(' ')));
    if(specific)return specific;
    const generic=vicinity.find(el=>/settings/i.test([el.getAttribute('aria-label'),el.getAttribute('title')].join(' ')));
    if(generic)return generic;
    const follow=exact('Following in inbox')[0] || exact('Not following in inbox')[0];
    if(follow){
      const r=follow.getBoundingClientRect();
      const nearby=vicinity.filter(el=>{
        const b=el.getBoundingClientRect();
        return b.x>=r.right-5 && b.x<r.right+100 && Math.abs(b.y-r.y)<35;
      });
      return nearby.sort((a,b)=>a.getBoundingClientRect().x-b.getBoundingClientRect().x)[0] || null;
    }
    return null;
  }
  const state={running:false,stop:false,done:[],failed:[],current:'',names:[],step:'',notice:'',hasRun:false,deadline:0,leaveSubmitted:false};
  const RUN_STORE='outlookGroupLeaverRun_v1';
  let writeQueue=Promise.resolve();
  const persistProgress=()=>{
    const snapshot={processed:state.done.length,completed:[...state.done],total:state.names.length,failed:[...state.failed],current:state.current,step:state.step,running:state.running,updatedAt:Date.now()};
    writeQueue=writeQueue.then(()=>browser.storage.local.set({[RUN_STORE]:snapshot})).catch(console.warn);
  };
  const step = s => {state.step=s;show('Working on '+state.current+': '+s);};
  let banner, bannerText, bannerDismissed=false;
  function show(s){
    // Dismissing the notification only hides its UI; processing and storage continue.
    if(!bannerDismissed){
      if(!banner || !banner.isConnected){
        banner=document.createElement('div');
        banner.id='outlook-group-leaver-status';
        banner.setAttribute('role','status');
        Object.assign(banner.style,{position:'fixed',bottom:'16px',right:'20px',zIndex:'2147483647',padding:'12px 38px 12px 12px',maxWidth:'390px',background:'#132d47',color:'white',font:'13px system-ui',borderRadius:'8px',boxShadow:'0 4px 22px #0008'});
        bannerText=document.createElement('span');
        const close=document.createElement('button');
        close.type='button';
        close.textContent='×';
        close.setAttribute('aria-label','Dismiss Outlook Group Leaver status');
        close.title='Dismiss status notification (processing continues)';
        Object.assign(close.style,{position:'absolute',top:'3px',right:'6px',background:'transparent',color:'#fff',border:'0',padding:'3px 5px',font:'bold 20px system-ui',lineHeight:'1',cursor:'pointer'});
        close.addEventListener('click',()=>{bannerDismissed=true;banner.remove();banner=null;bannerText=null;});
        banner.append(bannerText,close);
        document.body.appendChild(banner);
      }
      bannerText.textContent='Outlook Group Leaver | Successfully processed: '+state.done.length+'/'+state.names.length+' | '+s;
    }
    if(state.hasRun)persistProgress();
  }
  async function leave(name){
    if(lower(name)===KEEP)throw Error('Protected group');
    step('finding group in sidebar');
    const node=await until(()=>groupNode(name));
    click(actionable(node));
    await pause(400);
    step('verifying selected group');
    const selected=await until(()=>{
      const hdr=exact(name).find(el=>el.getBoundingClientRect().x>300);
      return hdr || null;
    },7000);
    if(!selected)throw Error('Selected group could not be verified');
    step('finding and clicking group settings gear');
    click(await until(gear,7000));
    step('waiting for Group Settings panel');
    await control('Group Settings');
    step("selecting Don't receive any group messages");
    const option=await control("Don't receive any group messages");
    const radio=option.closest('label,[role="radio"]') || option;
    click(radio);
    await pause(300);
    step('clicking Leave group link');
    click(await control('Leave group'));
    step('waiting for Leave confirmation');
    const dialog=await until(()=>Array.from(document.querySelectorAll('[role="dialog"],[role="alertdialog"]')).find(visible),7000);
    if(!lower(dialog.textContent).includes('leave') || !lower(dialog.textContent).includes(lower(name))) throw Error('Leave confirmation did not match group name');
    // Outlook sometimes renders the action outside the dialog's DOM subtree,
    // or places the visible word "Leave" inside an unlabeled button.
    step('waiting for Leave button to render');
    const leaveButton=await until(()=>{
      // The panel has already been verified to name this particular group.
      // Do not require the button to be inside its bounding box: Outlook's
      // dialog wrapper and the rendered Fluent UI button can differ.
      const buttons=Array.from(document.querySelectorAll('button, [role="button"]'))
        .filter(el=>visible(el)&&lower(el.textContent)==='leave');
      if(buttons.length===1)return buttons[0];
      // Use the exact Fluent UI markup provided from Firefox Inspector.
      const uiLabels=Array.from(document.querySelectorAll('span.ms-Button-label'))
        .filter(el=>visible(el)&&lower(el.textContent)==='leave')
        .map(el=>el.closest('button')).filter(Boolean);
      if(uiLabels.length===1)return uiLabels[0];
      return null;
    },10000);
    step('confirming Leave');
    state.leaveSubmitted=true;
    click(leaveButton);
    step('waiting for success popup and clicking OK');
    // Critical: absence of the group in the sidebar does NOT mean the final
    // success dialog has been acknowledged. Outlook can navigate to Groups
    // home while that dialog is still open.
    const ok=await until(()=>{
      const success=Array.from(document.querySelectorAll('div,span,p'))
        .filter(visible)
        .some(el=>{
          const t=lower(el.textContent);
          return t.includes('successfully left') && t.includes(lower(name)) && t.length<500;
        });
      if(!success)return null;
      const buttons=Array.from(document.querySelectorAll('button,[role="button"],input[type="button"]'))
        .filter(el=>visible(el)&&lower(el.value||el.textContent||el.getAttribute('aria-label'))==='ok');
      return buttons.length===1 ? buttons[0] : null;
    },15000).catch(()=>{throw Error('Leave clicked; final success/OK was not acknowledged. Check Outlook before retrying.');});
    click(ok);
    await until(()=>!visible(ok),8000).catch(()=>{throw Error('OK clicked but dialog remained open');});
    await pause(900);
  }
  // Only continue if the timeout can be recovered without risking another group's confirmation.
  async function clearFailedAttempt(name){
    const dialogs=()=>Array.from(document.querySelectorAll('[role="dialog"],[role="alertdialog"]')).filter(visible);
    let verifiedLateSuccess=false;
    for(const dialog of dialogs()){
      const text=lower(dialog.textContent);
      if(text.includes('successfully left') && text.includes(lower(name))){
        const choices=Array.from(document.querySelectorAll('button,[role="button"]')).filter(b=>visible(b)&&lower(b.textContent)==='ok');
        if(choices.length!==1)return false;
        click(choices[0]);
        verifiedLateSuccess=true;
      }else if(text.includes('leave') && text.includes(lower(name))){
        const choices=Array.from(document.querySelectorAll('button,[role="button"]')).filter(b=>visible(b)&&lower(b.textContent)==='cancel');
        if(choices.length!==1)return false;
        click(choices[0]);
      }else{return false;}
    }
    await pause(450);
    if(dialogs().length || !groupHeading())return false;
    // Once Leave is submitted, Outlook may still complete it asynchronously.
    // Without a late success confirmation, fail closed instead of risking a second confirmation.
    if(state.leaveSubmitted && !verifiedLateSuccess)return false;
    return true;
  }
  async function run(){
    bannerDismissed=false;
    state.hasRun=true;state.running=true;state.stop=false;state.done=[];state.failed=[];state.notice='';state.deadline=0;
    persistProgress();
    const targets=[...state.names];
    for(const [i,name] of targets.entries()){
      if(state.stop)break;
      if(lower(name)===KEEP)continue;
      if(!groupHeading() || !groupNode(name)){
        state.notice='Outlook changed to Groups home or the next group is no longer in the sidebar. Navigate back to the Groups list, re-scan, and restart.';
        break;
      }
      state.current=name;show(`${i+1}/${targets.length}: ${name}`);
      state.deadline=Date.now()+5000;
      state.leaveSubmitted=false;
      try{
        await leave(name);
        if(Date.now()>state.deadline)throw Error('Five-second timeout');
        state.done.push(name);
        show('Successfully left '+name);
      }catch(e){
        state.failed.push(`${name}: ${e.message}`);
        show(`Failed: ${name}. Checking if it is safe to continue.`);
        const safe=await clearFailedAttempt(name).catch(()=>false);
        if(!safe){
          state.notice='Stopped for safety: Outlook may still be processing the last removal, or an unresolved dialog exists.';
          break;
        }
        show(`Skipped failed group ${name}; continuing`);
      }finally{state.deadline=0;}
      await pause(450);
    }
    state.running=false;state.current='';state.step='';
    show(`Finished. Successful: ${state.done.length}. Failed: ${state.failed.length}. Remaining: ${Math.max(0,state.names.length-state.done.length-state.failed.length)}. ${state.stop?'Stopped by user.':''} ${state.notice} ${state.failed.join('; ')}`);
  }
  browser.runtime.onMessage.addListener(msg=>{
    if(msg.type==='progress')return (async()=>{
      if(state.hasRun)return {processed:state.done.length,total:state.names.length,running:state.running,current:state.current,restored:false};
      const data=await browser.storage.local.get(RUN_STORE);const saved=data[RUN_STORE];
      return {processed:saved?.processed||0,total:saved?.total||0,running:false,current:'',restored:!!saved};
    })();
    if(msg.type==='scan')return (async()=>{
      if(state.running) return {names:state.names,running:true,warning:'Already processing.'};
      const result=await expandedRows();
      return {names:result.names,running:false,warning:`Clicked More ${result.clicks} time(s). ${result.moreRemaining?'More may still be available; scan again.':'All currently rendered entries expanded.'} Review before starting.`};
    })();
    if(msg.type==='start')return (async()=>{
      if(state.running)return {message:'Already running.'};
      const result=await expandedRows();
      // Require the list to be fully expanded so no candidates are hidden.
      if(result.moreRemaining)return {message:'More still visible. Scan again before starting.'};
      // Never silently replace the user's checkbox selection with all scanned groups.
      const selected=msg.selected;
      if(!Array.isArray(selected) || !selected.length || selected.some(n=>typeof n!=='string'))
        return {started:false,message:'No valid groups selected. Scan and check the groups you wish to leave.'};
      const valid=new Set(result.names.map(lower));
      const requested=[...new Set(selected.map(norm))].filter(n=>!new Set([KEEP,'more','less','show more','show less']).has(lower(n)));
      if(!requested.length)return {started:false,message:'No removable groups selected. Your family stays protected.'};
      if(requested.some(n=>!valid.has(lower(n))))
        return {started:false,message:'The group list changed since scanning. Re-scan and review the checkboxes before starting.'};
      state.names=requested;
      void run();return {started:true,message:`Started on ${state.names.length} selected groups. Watch status in Outlook tab.`};
    })();
    if(msg.type==='stop'){state.stop=true;return Promise.resolve({message:'Stop requested; current step may finish.'});}
    return false;
  });
})();
