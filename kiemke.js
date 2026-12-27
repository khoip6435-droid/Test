const $=id=>document.getElementById(id), API=window.KIEMKE_API.replace(/\/$/,'');
const ZX='https://cdn.jsdelivr.net/npm/@zxing/browser@0.1.5/umd/zxing-browser.min.js';
const LABEL={pending:'Chờ gửi',sending:'Đang gửi',accepted:'Máy chủ đã nhận',synced:'Đã vào Google Sheets',failed:'Đồng bộ thất bại',held:'Chờ quản lý duyệt',rejected:'Bị từ chối'};
let db,live=false,syncing=false,again=false,last={code:'',seen:0};
const me=()=>({token:localStorage.getItem('kk_token'),name:localStorage.getItem('kk_name'),role:localStorage.getItem('kk_role')});
const say=t=>$('msg').textContent=t;

async function api(path,method='GET',body,token=me().token){
  if(!API)throw new Error('Chưa cấu hình URL Worker');
  const r=await fetch(API+path,{method,headers:{Authorization:'Bearer '+token},body:body&&JSON.stringify(body),signal:AbortSignal.timeout(15000)});
  const d=await r.json().catch(()=>({}));
  if(!r.ok)throw Object.assign(new Error(d.error||'HTTP '+r.status),{status:r.status});
  return d;
}
const idb=(mode,fn)=>new Promise((ok,no)=>{const t=db.transaction('events',mode),r=fn(t.objectStore('events'));t.oncomplete=()=>ok(r.result);t.onerror=t.onabort=()=>no(t.error)});
const all=()=>idb('readonly',s=>s.getAll());
// đọc-sửa-ghi trong một giao dịch để không đè mất ghi chú vừa sửa
const patch=(id,fn)=>idb('readwrite',s=>{const r=s.get(id);r.onsuccess=()=>{if(r.result){fn(r.result);s.put(r.result)}};return r});

async function render(){
  const rows=(await all()).sort((a,b)=>b.scanned_at.localeCompare(a.scanned_at)),n={};
  rows.forEach(e=>n[e.sync_status]=(n[e.sync_status]||0)+1);
  $('counts').textContent=Object.entries(n).map(([k,v])=>LABEL[k]+': '+v).join(' · ');
  $('list').replaceChildren(...rows.slice(0,10).map(e=>{
    const li=document.createElement('li'),b=document.createElement('button');
    li.textContent=`${e.barcode} · ${e.employee_name} · ${new Date(e.scanned_at).toLocaleTimeString('vi-VN')} · ${LABEL[e.sync_status]}${e.noteDirty?' (ghi chú chờ gửi)':''}${e.error?' – '+e.error:''}${e.note?' · “'+e.note+'”':''} `;
    b.textContent='Ghi chú';
    b.onclick=async()=>{const v=prompt('Ghi chú cho lượt này',e.note);if(v===null)return;
      await patch(e.event_id,x=>{x.note=v.slice(0,500);if(x.sync_status!=='pending')x.noteDirty=true});render();sync()};
    li.append(b);return li}));
}
async function add(code){
  const sid=$('session').value;
  if(!sid)return say('Chưa có phiên kiểm kê');
  const t=new Date().toISOString();
  try{await idb('readwrite',s=>s.add({event_id:crypto.randomUUID(),session_id:sid,barcode:code,employee_name:me().name,note:'',scanned_at:t,client_created_at:t,sync_status:'pending'}))}
  catch{return say('KHÔNG LƯU ĐƯỢC mã '+code+'. Hãy quét lại.')}
  say('✓ Đã lưu trên máy: '+code);navigator.vibrate?.(80);
  $('again').textContent='+1 '+code;$('again').hidden=false;$('again').onclick=()=>add(code);
  render();sync();
}
async function sync(){
  if(syncing){again=true;return}
  if(!navigator.onLine||!me().token)return;
  syncing=true;
  try{
    let rows=await all();
    const todo=rows.filter(e=>e.sync_status==='pending'||e.sync_status==='sending');
    for(let i=0;i<todo.length;i+=50){
      const part=todo.slice(i,i+50);
      for(const e of part)await patch(e.event_id,x=>x.sync_status='sending');
      const {results}=await api('/v1/events','POST',{events:part});
      for(const r of results){const sent=part.find(e=>e.event_id===r.event_id);if(sent)await patch(r.event_id,x=>{x.sync_status=r.status;x.error=r.error||'';if(x.note!==sent.note)x.noteDirty=true})}
    }
    rows=await all();
    for(const e of rows.filter(e=>e.noteDirty&&!['pending','sending','rejected'].includes(e.sync_status))){
      try{const r=await api(`/v1/events/${e.event_id}/note`,'PATCH',{note:e.note});await patch(e.event_id,x=>{x.sync_status=r.status;if(x.note===e.note)x.noteDirty=false})}
      catch(err){if(err.status!==403&&err.status!==404)throw err;await patch(e.event_id,x=>x.error=err.message)}
    }
    if(rows.some(e=>['accepted','held','failed'].includes(e.sync_status)))
      for(const s of await api('/v1/events?limit=200'))await patch(s.event_id,x=>{if(!['pending','sending'].includes(x.sync_status))x.sync_status=s.status});
  }catch(err){
    for(const e of await all())if(e.sync_status==='sending')await patch(e.event_id,x=>x.sync_status='pending');
    say('Chưa đồng bộ: '+err.message+' (dữ liệu vẫn nằm trên máy)');
  }
  syncing=false;render();
  if(again){again=false;sync()}
}
async function sessions(){
  let list=[];
  try{list=await api('/v1/sessions');localStorage.setItem('kk_sessions',JSON.stringify(list))}
  catch{list=JSON.parse(localStorage.getItem('kk_sessions')||'[]')}
  const cur=$('session').value,admin=me().role==='manager';
  $('session').replaceChildren(...list.filter(s=>admin||s.status==='open').map(s=>new Option(s.name+(s.status==='open'?'':' (đã đóng)'),s.id)));
  if([...$('session').options].some(o=>o.value===cur))$('session').value=cur;
}

function stop(){sessionId++;releaseCamera();reader=null;live=false;camera.hidden=true;$('flash').hidden=true;$('scan').textContent='Quét mã'}
async function start(){
  const sid=++sessionId;live=true;camera.hidden=false;$('scan').textContent='Dừng camera';say('Đang mở camera…');
  try{
    if(!window.ZXingBrowser)await loadScript(ZX,15000);
    if(sid!==sessionId)return;
    releaseCamera();
    const t=CAM_ENV.tuning,t0=Date.now();let hard=false;
    const r=reader=createReader(false,t.delay);
    const onResult=res=>{
      if(sid!==sessionId)return;
      if(!res){if(t.tryHarder&&!hard&&Date.now()-t0>2500&&r.setHints){hard=true;r.setHints(buildHints(true))}return}
      const code=barcodeString(res.getText()),now=Date.now();
      // mã còn nằm trong khung thì không ghi lại; đưa ra ngoài 1,5 giây rồi đưa vào = lượt mới
      const repeat=code===last.code&&now-last.seen<1500;
      last={code,seen:now};
      if(code&&!repeat)add(code);
    };
    await openScanner(sid,r,onResult,null);
    if(sid!==sessionId)return releaseCamera();
    let track=activeVideoTrack();
    const lens=await pickBackLensId(track);
    if(lens&&sid===sessionId){releaseCamera();await openScanner(sid,r,onResult,lens);track=activeVideoTrack()}
    const caps=await tuneTrack(track);
    if(sid!==sessionId)return releaseCamera();
    $('flash').hidden=!caps.torch;say('Đưa mã vạch vào khung');
  }catch(err){if(sid===sessionId){stop();say(cameraErrorMessage(err))}}
}
async function show(){
  const u=me();
  $('login').hidden=!!u.token;$('app').hidden=!u.token;
  if(!u.token)return;
  $('who').textContent='Nhân viên: '+u.name;$('admin').hidden=u.role!=='manager';
  await sessions();render();sync();
}
$('enter').onclick=async()=>{
  const name=(localStorage.getItem('kk_name')||$('name').value).trim(),token=$('token').value.trim();
  if(!name||!token)return alert('Nhập tên và mã truy cập');
  try{const u=await api('/v1/me','GET',null,token);localStorage.setItem('kk_token',token);localStorage.setItem('kk_name',name);localStorage.setItem('kk_role',u.role);$('token').value='';show()}
  catch(err){alert(err.message)}
};
$('logout').onclick=()=>{stop();['kk_token','kk_role','kk_name'].forEach(k=>localStorage.removeItem(k));$('name').value='';show()};
$('scan').onclick=()=>live?stop():start();
$('flash').onclick=async()=>{try{await activeVideoTrack().applyConstraints({advanced:[{torch:!flashOn}]});flashOn=!flashOn}catch{say('Không bật được đèn')}};
$('manual').onkeydown=e=>{const c=barcodeString(e.target.value);if(e.key==='Enter'&&c){add(c.slice(0,64));e.target.value=''}};
$('sync').onclick=async()=>{await sessions();sync()};
const act=fn=>async()=>{try{const d=await fn();$('out').textContent=JSON.stringify(d,null,1);await sessions()}catch(err){$('out').textContent=err.message}};
$('create').onclick=act(()=>api('/v1/sessions','POST',{name:$('sname').value.trim()}));
$('open').onclick=act(()=>api(`/v1/sessions/${$('session').value}/open`,'POST'));
$('close').onclick=act(()=>confirm('Đóng phiên đang chọn?')?api(`/v1/sessions/${$('session').value}/close`,'POST'):{});
$('adduser').onclick=act(()=>api('/v1/users','POST',{name:$('uname').value.trim(),role:'staff'}));
$('retry').onclick=act(()=>api('/v1/retry','POST'));
document.querySelectorAll('[data-get]').forEach(b=>b.onclick=act(()=>api(`/v1/${b.dataset.get}?limit=200&session_id=${$('session').value}`)));
const net=()=>$('net').textContent=navigator.onLine?'🟢 Có mạng':'🔴 Mất mạng';
addEventListener('online',()=>{net();sync()});addEventListener('offline',net);
document.addEventListener('visibilitychange',()=>document.hidden?stop():sync());
addEventListener('pagehide',stop);setInterval(sync,15000);net();
if('serviceWorker'in navigator)navigator.serviceWorker.register('sw.js');
const open=indexedDB.open('kiemke',1);
open.onupgradeneeded=()=>open.result.createObjectStore('events',{keyPath:'event_id'});
open.onsuccess=()=>{db=open.result;show()};
open.onerror=()=>say('Không mở được bộ nhớ máy, KHÔNG quét.');
