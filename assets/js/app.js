(() => {
const defaults=window.TRIP_DEFAULTS;const participantId=sessionStorage.getItem('tripParticipantId')||'unknown';const stateKey='tasimState:'+participantId;const state=JSON.parse(localStorage.getItem(stateKey)||'{}');
const save=()=>localStorage.setItem(stateKey,JSON.stringify(state));const $=id=>document.getElementById(id);
function showAccount(participant){const el=$('accountName');if(el&&participant){const name=participant.firstName&&participant.lastName?participant.firstName+' '+participant.lastName:(participant.firstName||'');el.textContent=name?'שלום, '+name:'מחובר'}}
const initialName=document.documentElement.dataset.participantName||'';
if(initialName)showAccount({firstName:initialName});
window.addEventListener('trip-auth-ready',e=>showAccount(e.detail));
const logoutButton=$('logoutButton');
if(logoutButton)logoutButton.addEventListener('click',()=>{
 logoutButton.disabled=true;logoutButton.textContent='מתנתק...';
 const token=sessionStorage.getItem('tripSession')||'';
 const loginUrl='https://script.google.com/macros/s/AKfycbyh3pBgCwg6_DYTZiz9oQ5srd3LpHhmI4g9jJolORUIjnUCYVq1Jbw8pva_P7Apbn_hBA/exec?page=participant';
 const finish=()=>{sessionStorage.removeItem('tripSession');sessionStorage.removeItem('tripParticipantId');location.replace(loginUrl)};
 const cb='tripLogout_'+Date.now();window[cb]=()=>{delete window[cb];finish()};
 const script=document.createElement('script');script.src=ADMIN_API+'?api=logoutParticipant&token='+encodeURIComponent(token)+'&callback='+cb;script.onerror=finish;document.head.appendChild(script);
 setTimeout(finish,4000);
});
const completed=state.completed||(state.completed={});const flight=new Date(defaults.flightDate).getTime();
const ADMIN_API='https://script.google.com/macros/s/AKfycbyh3pBgCwg6_DYTZiz9oQ5srd3LpHhmI4g9jJolORUIjnUCYVq1Jbw8pva_P7Apbn_hBA/exec';
function loadSiteFeatures(){
 const callback='tripPublic_'+Date.now()+'_'+Math.floor(Math.random()*100000);
 window[callback]=data=>{try{const features=data.settings?.features||{};document.querySelectorAll('.nav [data-view]').forEach(b=>{const key=b.dataset.view;if(features[key]===false){b.hidden=true;const panel=$('view-'+key);if(panel)panel.hidden=true}});const active=document.querySelector('.nav button.active');if(active?.hidden){const first=[...document.querySelectorAll('.nav button')].find(b=>!b.hidden);if(first)first.click()}}finally{delete window[callback];script.remove()}};
 const script=document.createElement('script');script.src=ADMIN_API+'?api=public&callback='+callback;script.onerror=()=>{delete window[callback];script.remove()};document.head.appendChild(script);
}
loadSiteFeatures();
function countdown(){let ms=Math.max(0,flight-Date.now());const vals=[Math.floor(ms/86400000),Math.floor(ms%86400000/3600000),Math.floor(ms%3600000/60000),Math.floor(ms%60000/1000)];['days','hours','minutes','seconds'].forEach((id,i)=>$(id).textContent=String(vals[i]).padStart(2,'0'));$('hundredths').textContent=String(Math.floor(ms%1000/10)).padStart(2,'0')}
setInterval(countdown,50);countdown();
function renderDays(){
 const root=$('daysCalendar');if(!root)return;root.innerHTML='';
 const start=new Date();start.setHours(0,0,0,0);const end=new Date(defaults.flightDate);end.setHours(0,0,0,0);
 const total=Math.max(1,Math.ceil((end-start)/86400000)+1);let passed=0;
 for(let i=0;i<total;i++){const d=new Date(start);d.setDate(start.getDate()+i);const key='day-'+d.toISOString().slice(0,10);const past=d<new Date(new Date().setHours(0,0,0,0));const marked=state.days?.[key]??past;if(marked)passed++;
  const b=document.createElement('button');b.type='button';b.className='day-cell'+(marked?' day-done':'');
  const gregorian=d.toLocaleDateString('he-IL',{day:'numeric',month:'short'});
  const hebrew=d.toLocaleDateString('he-IL-u-ca-hebrew',{day:'numeric',month:'short'});
  b.innerHTML='<strong>'+d.getDate()+'</strong><small class="gregorian-date">'+gregorian+'</small><small class="hebrew-date">עברי: '+hebrew+'</small><span>'+(marked?'✕':'')+'</span>';
  b.title=gregorian+' · '+hebrew;b.addEventListener('click',()=>{state.days=state.days||{};state.days[key]=!marked;save();renderDays()});root.append(b);
 }
 $('daysProgress').textContent=passed+' מתוך '+total+' ימים מסומנים כעברו. אפשר לשנות סימון בלחיצה.';
}
renderDays();
const nav=document.querySelector('.nav');nav.addEventListener('click',e=>{const b=e.target.closest('[data-view]');if(!b)return;document.querySelectorAll('.nav button').forEach(x=>x.classList.toggle('active',x===b));document.querySelectorAll('.view').forEach(x=>x.classList.toggle('active',x.id==='view-'+b.dataset.view));});
function renderList(target,items,key){const root=$(target);root.innerHTML='';const days=defaults.packingUnlockDays[key],open=Date.now()>=flight-days*86400000;root.classList.toggle('locked',!open);if(!open){root.innerHTML='<div class="notice">🔒 הרשימה תיפתח '+days+' ימים לפני הטיסה. המנהל יוכל לשנות את מועד הפתיחה.</div>';return}items.forEach((it,i)=>{const id=key+'-'+i;const row=document.createElement('label');row.className='task';row.innerHTML='<input type="checkbox"><span></span><span class="muted"></span>';const cb=row.querySelector('input');cb.checked=!!completed[id];row.querySelectorAll('span')[0].textContent=it[0];row.querySelectorAll('span')[1].textContent='× '+it[1];cb.addEventListener('change',()=>{completed[id]=cb.checked;save();updateProgress()});root.append(row)})}
function updateProgress(){const total=Object.keys(defaults.packing).reduce((n,k)=>n+defaults.packing[k].length,0);const done=Object.values(completed).filter(Boolean).length;$('packingCount').textContent=done+' מתוך '+total;$('packingBar').style.width=(done/total*100)+'%'}
renderList('suitcaseList',defaults.packing.suitcase,'suitcase');renderList('trolleyList',defaults.packing.trolley,'trolley');renderList('backpackList',defaults.packing.backpack,'backpack');
defaults.departureChecklist.forEach((item,i)=>{const row=document.createElement('label');row.className='task';row.innerHTML='<input type="checkbox"><span></span>';row.querySelector('span').textContent=item;row.querySelector('input').checked=!!completed['exit-'+i];row.querySelector('input').addEventListener('change',e=>{completed['exit-'+i]=e.target.checked;save()});$('exitList').append(row)});
$('todayButton').addEventListener('click',()=>{$('todayMessage').classList.toggle('hidden');state.daySeen=true;save()});$('todayMessage').classList.toggle('hidden',!state.daySeen);

$('budgetAdd').addEventListener('click',()=>{const name=$('expenseName').value.trim(),amount=Number($('expenseAmount').value);if(!name||!Number.isFinite(amount)||amount<=0)return;const arr=state.expenses||(state.expenses=[]);arr.push({name,amount});$('expenseName').value='';$('expenseAmount').value='';renderExpenses();save()});function renderExpenses(){const arr=state.expenses||[];$('expenseList').innerHTML=arr.map(x=>'<div class="task"><span>'+escapeHtml(x.name)+'</span><strong>₪'+x.amount.toFixed(2)+'</strong></div>').join('');$('expenseTotal').textContent='סה״כ: ₪'+arr.reduce((s,x)=>s+x.amount,0).toFixed(2)}function escapeHtml(s){return s.replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}renderExpenses();
$('weightSave').addEventListener('click',()=>{state.weights={suitcase:$('suitcaseWeight').value,trolley:$('trolleyWeight').value};save();$('weightSaved').textContent='המשקלים נשמרו במכשיר הזה.'});if(state.weights){$('suitcaseWeight').value=state.weights.suitcase||'';$('trolleyWeight').value=state.weights.trolley||''}updateProgress();
function updateFlight(){
 if(!state.flightStarted){$('flightElapsed').textContent='לחצו על התחלת סימולטור כדי להתחיל את המשחק בן 12 השעות.';return}
 const elapsed=Math.max(0,Date.now()-state.flightStarted),total=12*60*60*1000,remaining=Math.max(0,total-elapsed);
 const h=Math.floor(remaining/3600000),m=Math.floor(remaining%3600000/60000),s=Math.floor(remaining%60000/1000);
 $('flightElapsed').textContent=remaining===0?'🎉 נחתנו! הסימולטור הסתיים.':'זמן שנותר בסימולטור: '+h+' שעות, '+m+' דקות ו-'+s+' שניות.';
}
$('flightStart').addEventListener('click',()=>{if(!state.flightStarted||Date.now()-state.flightStarted>=12*60*60*1000)state.flightStarted=Date.now();save();updateFlight()});
updateFlight();setInterval(updateFlight,1000);
})();