/* Shared by the two private manager pages: login, menu, messages, undo, uploads. */
const API_URL="https://script.google.com/macros/s/AKfycbxvuD3KWeF_6x0Mrqy7A8OEIN1Z-yZS0SNwzoZvgJBRwjX1qw-B-BXqeBV7dZf55k0w/exec";
const PAGE_ORDERS='studio-mz7q4x.html',PAGE_SHOP='studio-mz7q4x-shop.html',PAGE_REVIEWS='studio-mz7q4x-reviews.html',PAGE_SITE='studio-mz7q4x-website.html';
const $=id=>document.getElementById(id);
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const money=n=>{const c=Math.round((+n||0)*100);return '$'+(c%100?(c/100).toFixed(2):c/100)};
const first=s=>String(s||'').trim().split(/\s+/)[0]||'the client';
const plural=(n,w)=>`${n} ${w}${n===1?'':'s'}`;

const ICONS={
  globe:'<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3c3 3 3 15 0 18M12 3c-3 3-3 15 0 18"/>',
  star:'<path d="M12 3l2.6 5.6 6.1.7-4.5 4.2 1.2 6L12 16.6 6.6 19.5l1.2-6L3.3 9.3l6.1-.7z"/>',
  brush:'<path d="M14 4l6 6-9 9a4 4 0 0 1-6 0c1.5-.5 1-2.5 1-4a3 3 0 0 1 2-3z"/>',box:'<path d="M3 8l9-5 9 5v8l-9 5-9-5zM3 8l9 5 9-5M12 13v8"/>',
  cards:'<rect x="8" y="3" width="12" height="16" rx="2"/><path d="M4 7v12a2 2 0 0 0 2 2h9"/>',gear:'<path d="M4 7h10M18 7h2M4 17h2M10 17h10"/><circle cx="16" cy="7" r="2"/><circle cx="8" cy="17" r="2"/>',
  search:'<circle cx="11" cy="11" r="7"/><path d="M16.5 16.5L21 21"/>',refresh:'<path d="M20 11a8 8 0 1 0-2 6M20 4v7h-7"/>',close:'<path d="M6 6l12 12M18 6L6 18"/>',
  plus:'<path d="M12 5v14M5 12h14"/>',up:'<path d="M12 16V4M7 9l5-5 5 5M4 20h16"/>',mail:'<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/>',
  chev:'<path d="M6 9l6 6 6-6"/>',wait:'<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',pen:'<path d="M4 20l1-5L16 4l4 4L9 19z"/>',folder:'<path d="M3 6h6l2 3h10v10H3z"/>',
  photo:'<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 16l5-5 5 5 3-3 5 4"/>',chat:'<path d="M4 5h16v11H10l-5 4v-4H4z"/>',truck:'<path d="M3 6h11v10H3zM14 10h4l3 3v3h-7"/><circle cx="7" cy="18" r="2"/><circle cx="17" cy="18" r="2"/>',check:'<path d="M5 13l4 4L19 7"/>',gift:'<path d="M4 11h16v9H4zM3 7h18v4H3zM12 7v13M12 7c-2-4-6-4-6-1.500 0 1.500 3 1.500 6 1.500 3 0 6 0 6-1.500 0-2.500-4-2.500-6 1.500"/>'};
const icon=n=>`<svg class="i" viewBox="0 0 24 24" aria-hidden="true">${ICONS[n]||''}</svg>`;

/* ---- login: the key comes from the private email link, the PIN from you */
const KK='mewzu-admin-key',PK='mewzu-admin-pin';
{const m=location.hash.match(/k=([\w-]+)/);if(m){localStorage.setItem(KK,m[1]);history.replaceState(null,'',location.pathname)}}
const KEY=localStorage.getItem(KK);
let PIN=localStorage.getItem(PK)||'';
const api=(action,args)=>{const body=JSON.stringify({action,args:[KEY+'|'+PIN,...args]});
  return fetch(API_URL,{method:'POST',body,keepalive:body.length<50000}).then(r=>r.text()).then(t=>{let j;try{j=JSON.parse(t)}catch(e){throw new Error('The system is updating. Try again in a minute.')}
    if(!j.ok)throw new Error(j.error==='Unknown action'?'This part is still updating. Try again in 10 minutes.':j.error||'Something went wrong');return j.data})};

/* Last answer, kept until the tab closes, so switching pages shows something right away. */
const keep=(k,v)=>{try{sessionStorage.setItem('mewzu-c-'+k,JSON.stringify(v))}catch(e){}};
const kept=k=>{try{return JSON.parse(sessionStorage.getItem('mewzu-c-'+k))}catch(e){return null}};
const forget=()=>['adminList','adminShop','adminGacha','adminReviews','adminSite'].forEach(k=>{try{sessionStorage.removeItem('mewzu-c-'+k)}catch(e){}});

/* ---- page frame */
document.body.insertAdjacentHTML('afterbegin',`
<div class="lock" id="lock" hidden><img src="assets/logo-full.png" alt="MEWZU"><h1>MEWZU manager</h1><p>Open the private link from the email "your private order manager link". It logs you in on this device.</p></div>
<div class="lock" id="pinBox" hidden><img src="assets/logo-full.png" alt="MEWZU"><h1 id="pinTitle">Enter your PIN</h1><p id="pinNote"></p>
  <form id="pinForm"><input id="pin" type="password" inputmode="numeric" autocomplete="current-password" pattern="[0-9]*" maxlength="8" aria-label="PIN">
  <input id="pin2" type="password" inputmode="numeric" autocomplete="new-password" pattern="[0-9]*" maxlength="8" aria-label="Repeat PIN" placeholder="repeat" hidden>
  <button class="btn main wide">Unlock</button></form><p id="pinErr" role="alert" style="color:var(--bad)"></p></div>
<div id="app" hidden><header id="head"></header><main id="list"></main><nav class="menu" id="menu" aria-label="Manager"></nav></div>
<dialog id="dlg"><div class="sheet" id="sheet"></div></dialog><dialog id="ask"></dialog><div class="toast" id="toast" role="status"></div>`);

function drawMenu(here){
  const l=kept('adminList'),s=kept('adminShop');
  const nC=l?l.orders.filter(o=>turn(o,l.slots).who==='me').length:'',nS=s?s.orders.filter(shopTodo).length:'';
  $('menu').innerHTML=`<img class="logo" src="assets/logo-full.png" alt="MEWZU">`+[['commissions',PAGE_ORDERS,'brush','Commissions',nC],['orders',PAGE_SHOP+'#orders','box','Shop orders',nS],['cards',PAGE_SHOP+'#cards','cards','Cards',''],['gacha',PAGE_SHOP+'#gacha','gift','Gacha',''],['reviews',PAGE_REVIEWS,'star','Reviews',''],['website',PAGE_SITE,'globe','Website',''],['settings',PAGE_SHOP+'#shop-settings','gear','Settings','']]
    .map(([k,h,i,t,n])=>`<a href="${h}" data-go="${k}"${k===here?' aria-current="page"':''}>${icon(i)}<span>${t}</span><b${n?` aria-label="${n} to do"`:''}>${n||''}</b></a>`).join('');
}
const shopTodo=o=>o.status==='Paid'||o.status==='Waiting for shipping quote';

/* ---- dates: the sheet sends "Tue 22 Dec", so pick the year closest to today */
function dayDiff(s){const m=String(s||'').match(/(\d{1,2}) ([A-Z][a-z]{2})/);if(!m)return null;
  const mo='JanFebMarAprMayJunJulAugSepOctNovDec'.indexOf(m[2])/3,now=new Date(),t=new Date(now.getFullYear(),now.getMonth(),now.getDate());
  const d=[-1,0,1].map(y=>Math.round((new Date(t.getFullYear()+y,mo,+m[1])-t)/864e5));return d.sort((a,b)=>Math.abs(a)-Math.abs(b))[0]}
function dueTag(s){const d=dayDiff(s);if(d==null)return '';
  return d<0?`<span class="tag bad">${plural(-d,'day')} late</span>`:d===0?'<span class="tag hi">Due today</span>':d===1?'<span class="tag hi">Due tomorrow</span>':`<span class="tag gray">Due ${esc(String(s).replace(/,.*/,''))}</span>`}

/* ---- commissions: whose turn is it, and what is the next step? (used here for the menu number too) */
const FINISHED=['Done','Delivered','Cancelled','Tip / donation'];
const UNPAID=['New','Waiting for payment'];
const wantsChanges=o=>{const f=o.feedback||'';return o.status==='Sketching'&&f.lastIndexOf('Changes asked')>f.lastIndexOf('Sketch APPROVED')};
function turn(o,slots){const sk=!!o.sketchDue,st=o.status;
  if(FINISHED.includes(st))return {who:'done',text:st};
  if(UNPAID.includes(st))return {who:'client',text:'Waiting for payment'};
  if(st==='Sketch sent')return {who:'client',text:'Waiting for sketch approval'};
  if(st==='Paid'){const t=x=>new Date('1 '+x).getTime(),later=slots&&o.month&&t(o.month)>t(slots.month);
    return {who:later?'later':'me',text:sk?'Start the sketch':'Start drawing',due:o.sketchDue||o.finalDue}}
  if(st==='Sketching'&&sk)return wantsChanges(o)?{who:'me',text:'Change the sketch',due:o.finalDue}:{who:'me',text:'Send the sketch',due:o.sketchLink?o.finalDue:o.sketchDue};
  if(st==='Sketching'||st==='Coloring')return {who:'me',text:'Send the final art',due:o.finalDue};
  return {who:'me',text:'Check this order',due:o.finalDue}}

/* ---- messages, undo, questions */
let tt;
function toast(msg,err,undo){const t=$('toast');($('dlg').open?$('dlg'):document.body).append(t);
  t.innerHTML=`<span>${esc(msg)}</span>${undo?'<button type="button">Undo</button>':''}`;t.className='toast on'+(err?' err':'');
  if(undo)t.querySelector('button').onclick=undo;
  clearTimeout(tt);tt=setTimeout(()=>t.className='toast',undo?HOLD:err?6000:3000)}
/* Status changes wait a few seconds before they are sent, so a wrong tap can be undone before the client gets an email. */
const HOLD=6000;let pending=null,sending=Promise.resolve();
function undoable(msg,send,revert){flush();
  pending={send,revert,timer:setTimeout(flush,HOLD)};
  toast(msg,false,()=>{const p=pending;if(!p)return;pending=null;clearTimeout(p.timer);p.revert();toast('Undone. Nothing was sent.')})}
function flush(){if(!pending)return sending;const p=pending;pending=null;clearTimeout(p.timer);$('toast').className='toast';
  sending=p.send().catch(e=>{p.revert();toast('Not saved: '+e.message,true)});return sending}
addEventListener('pagehide',flush);
document.addEventListener('visibilitychange',()=>{if(document.hidden)flush()});
const send=async(action,args)=>{await flush();return api(action,args)};

function ask(title,text,yes,no){return new Promise(res=>{const d=$('ask');
  d.innerHTML=`<h2>${esc(title)}</h2><p>${esc(text)}</p><div class="grid2"><button type="button" class="btn" value="">${esc(no||'Go back')}</button><button type="button" class="btn main" value="y">${esc(yes)}</button></div>`;
  let ok=false;d.onclick=e=>{const b=e.target.closest('button');if(b){ok=!!b.value;d.close()}};d.onclose=()=>res(ok);d.showModal()})}

/* ---- detail sheet. On a phone the Back button closes it. sheetDirty() may be set by the page. */
const wide=()=>matchMedia('(min-width:1000px)').matches;
let sheetDirty=()=>false,onSheetClose=()=>{};
function showSheet(html,keepScroll){const d=$('dlg'),y=d.scrollTop;$('sheet').innerHTML=html;
  if(!d.open){if(wide())d.show();else{d.showModal();history.pushState({sheet:1},'')}}
  document.body.classList.toggle('panel',wide());d.scrollTop=keepScroll?y:0}
const canLeave=async()=>!sheetDirty()||ask('Leave without saving?','Your changes to this card will be lost.','Leave','Keep editing');
async function closeSheet(force){if(!$('dlg').open)return true;if(!force&&!await canLeave())return false;$('dlg').close();return true}
$('dlg').addEventListener('close',()=>{document.body.append($('toast'));document.body.classList.remove('panel');onSheetClose();if(history.state&&history.state.sheet)history.back()});
$('dlg').addEventListener('cancel',e=>{e.preventDefault();closeSheet()});
$('dlg').addEventListener('click',e=>{if(e.target===$('dlg')&&!wide()||e.target.closest('[data-close]'))closeSheet()});
addEventListener('keydown',e=>{if(e.key==='Escape'&&$('dlg').open&&wide()&&!$('ask').open)closeSheet()});
addEventListener('popstate',async()=>{if($('dlg').open&&!wide()){if(sheetDirty()){history.pushState({sheet:1},'');closeSheet()}else $('dlg').close()}});
const sheetHead=(title,sub)=>`<div class="sh-h"><div><h2>${esc(title)}</h2>${sub?`<p>${sub}</p>`:''}</div><button type="button" class="ib" data-close aria-label="Close">${icon('close')}</button></div>`;
const fold=(title,sub,body,attr)=>`<details class="fold" ${attr||''}><summary><div><h3>${title}</h3>${sub?`<div class="sub">${sub}</div>`:''}</div><span class="chev">${icon('chev')}</span></summary><div class="in">${body}</div></details>`;
const mailLine=(yes,who,what)=>`<p class="mail">${icon('mail')}${yes?`${esc(who)} gets ${what||'an email'}`:'No email is sent'}</p>`;
function busy(on,msg){document.querySelectorAll('#sheet button:not([data-close]),#sheet input,#sheet select,#sheet textarea').forEach(b=>b.disabled=on);if(on)toast(msg||'Saving…')}
const copyText=(t,label)=>navigator.clipboard.writeText(t).then(()=>toast(label+' copied'),()=>toast('Copying is blocked here',true));

/* ---- notes save themselves when you leave the box */
const notesHtml=v=>`<div class="sec"><h3>My notes <span class="saved" id="noteState">Saves by itself</span></h3><textarea id="notes" aria-label="My notes" placeholder="Only you see this">${esc(v)}</textarea></div>`;

/* ---- loading + PIN */
let settingPin=false;
function askPin(isNew,err){settingPin=isNew;$('app').hidden=true;$('pinBox').hidden=false;$('pin2').hidden=!isNew;
  $('pinTitle').textContent=isNew?'Choose your PIN':'Enter your PIN';
  $('pinNote').textContent=isNew?'Pick 6 to 8 digits that only you know. You need it on any new phone or browser.':'One PIN for commissions and shop.';
  $('pinErr').textContent=err||'';$('pin').value=$('pin2').value='';$('pin').focus()}
/* Gets the page's data. Shows the kept copy first, then the fresh one. use(data) draws the page. */
async function fetchPage(action,use,quiet){
  const old=kept(action);
  if(old&&PIN&&!quiet){$('app').hidden=false;use(old)}
  else if(!quiet){$('app').hidden=false;$('list').innerHTML='<p class="empty"><span class="spin"></span><br>Loading…</p>'}
  $('app').classList.add('loading');
  await flush();
  return api(action,[]).then(d=>{if(pending)return;keep(action,d);$('pinBox').hidden=true;$('app').hidden=false;use(d);return d}).catch(e=>{
    if(e.message==='SET_PIN'||/PIN/.test(e.message)){forget();if(e.message!=='SET_PIN'){localStorage.removeItem(PK);PIN=''}closeSheet(true);return askPin(e.message==='SET_PIN',/_PIN$/.test(e.message)?'':e.message)}
    if(/not valid/.test(e.message)){forget();localStorage.removeItem(KK);localStorage.removeItem(PK)}
    if(old&&!/not valid/.test(e.message))toast('Could not refresh: '+e.message,true);else $('list').innerHTML=`<p class="empty"><b>That didn't load</b>${esc(e.message)}</p>`})}
function start(load){
  if(!KEY){$('lock').hidden=false;return false}
  $('pinForm').addEventListener('submit',e=>{e.preventDefault();const a=$('pin').value.trim(),b=$('pin2').value.trim();$('pinErr').textContent='';
    if(!/^\d{6,8}$/.test(a))return $('pinErr').textContent='Use 6 to 8 digits.';
    if(settingPin&&a!==b)return $('pinErr').textContent='The two PINs are different.';
    const go=()=>{PIN=a;localStorage.setItem(PK,a);$('pinBox').hidden=true;load()};
    if(settingPin)api('adminSetPin',[a]).then(go).catch(er=>$('pinErr').textContent=er.message);else go()});
  load();return true}
/* After this page is ready, quietly get the other page too: its number shows in the menu and it opens at once. */
function warm(action,here){if(!kept(action))api(action,[]).then(d=>{keep(action,d);drawMenu(here)}).catch(()=>{})}

/* ---- files */
const shrink=(file,max,q,always)=>new Promise((res,rej)=>{if(!/^image\/(jpeg|png|webp)/.test(file.type)&&!always)return res(null);
  const img=new Image();img.onload=()=>{const k=Math.min(1,max/Math.max(img.width,img.height));if(k===1&&file.size<6e6&&!always){URL.revokeObjectURL(img.src);return res(null)}
    const c=document.createElement('canvas');c.width=Math.round(img.width*k);c.height=Math.round(img.height*k);c.getContext('2d').drawImage(img,0,0,c.width,c.height);
    URL.revokeObjectURL(img.src);c.toBlob(b=>res(b),'image/jpeg',q)};img.onerror=()=>rej(new Error('This picture could not be read'));img.src=URL.createObjectURL(file)});
const b64=blob=>new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(String(r.result).split(',')[1]);r.onerror=rej;r.readAsDataURL(blob)});
