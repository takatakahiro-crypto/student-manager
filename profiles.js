'use strict';
// Photo references stay in the authenticated workspace. Images stay in private Storage.
// Exact, unique full-record matches prevent reassignment when Excel rows are reordered.
const PHOTO_BUCKET='student-profile-photos-v24';
const PHOTO_ID=/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i;
const photoUrls=new Map();let photoGeneration=0,profileBusy=false,profileGeneration=0;
function photoRefs(d=data){return d.profilePhotos||[]}
function validProfiles(d){let a=d.profilePhotos;if(a===undefined)return true;if(!Array.isArray(a)||a.length>10000)return false;let ids=new Set(),records=new Set();return a.every(p=>{if(!p||!PHOTO_ID.test(p.id||'')||!['main','archive'].includes(p.group)||!Array.isArray(p.row)||p.row.length!==initial[p.group].headers.length||!p.row.every(v=>typeof v==='string')||!p.row[2].trim())return false;let k=p.group+JSON.stringify(p.row);if(ids.has(p.id)||records.has(k))return false;ids.add(p.id);records.add(k);return true})}
function rowEquals(a,b){return JSON.stringify(a)===JSON.stringify(b)}
function uniqueRecord(d,g,r){return d[g].rows.filter(x=>rowEquals(x,r)).length===1}
function photoRef(g,r){return uniqueRecord(data,g,r)?photoRefs().find(p=>p.group===g&&rowEquals(p.row,r)):undefined}
function assertPhotoMatches(d,refs){for(const p of refs){if(!uniqueRecord(d,p.group,p.row))throw Error('写真付きの学生が原本と一致しません。誤登録防止のため中止しました。先にアプリ内で学生情報を編集するか、写真を削除してください。')}}
function carryProfiles(next){const refs=photoRefs();assertPhotoMatches(next,refs);if(refs.length||data.profilePhotos)next.profilePhotos=structuredClone(refs);else assertPhotoMatches(next,photoRefs(next));return next}
function onStudentEdit(g,i,r){let old=i<0?null:data[g].rows[i],ref=old?photoRef(g,old):undefined;let next=data[g].rows.filter((_,j)=>j!==i);if((ref&&next.some(x=>rowEquals(x,r)))||photoRefs().some(p=>p!==ref&&p.group===g&&rowEquals(p.row,r)))throw Error('同一の学生情報があるため写真を安全に紐付けできません。');if(ref)ref.row=r.slice()}
function onStudentDelete(g,i){if(photoRefs().some(p=>p.group===g&&rowEquals(p.row,data[g].rows[i])))throw Error('先に学生プロフィールの写真を削除してください。')}
function resetPhotoUrls(){photoGeneration++;for(let u of photoUrls.values())URL.revokeObjectURL(u);photoUrls.clear()}
function photoPath(uid,id){if(!PHOTO_ID.test(uid)||!PHOTO_ID.test(id))throw Error('写真IDが不正です');return uid+'/'+id+'.jpg'}
async function photoFetch(method,id,blob){const auth=session;if(!auth)throw Error('ログインが必要です');await refreshSession();if(!session||session.uid!==auth.uid)throw Error('ログインが変更されました');const path=photoPath(auth.uid,id),headers={apikey:cfg.key,Authorization:'Bearer '+session.access_token};let url=cfg.url+'/storage/v1/object/'+(method==='GET'?'authenticated/':'')+PHOTO_BUCKET+'/'+path,options={method,headers,cache:'no-store'};if(method==='POST'){let form=new FormData();form.append('cacheControl','0');form.append('',blob,id+'.jpg');options.body=form;headers['x-upsert']='false'}if(method==='DELETE'){url=cfg.url+'/storage/v1/object/'+PHOTO_BUCKET;headers['Content-Type']='application/json';options.body=JSON.stringify({prefixes:[path]})}let res=await fetch(url,options);if(!res.ok)throw Error('写真ストレージ通信エラー ('+res.status+')');return method==='GET'?res.blob():undefined}
function avatarBox(big=false){let el=document.createElement('span');el.className='student-avatar'+(big?' large':'');el.textContent='👤';el.setAttribute('aria-label','写真なし');return el}
async function paintAvatar(el,ref,gen,guard=()=>true){if(!ref||!session)return;let uid=session.uid;try{let u=photoUrls.get(ref.id);if(!u){let b=await photoFetch('GET',ref.id);if(!/^image\/jpeg(?:;|$)/i.test(b.type)||b.size>1024*1024)throw Error('画像形式');if(gen!==photoGeneration||session?.uid!==uid||!el.isConnected||!guard())return;u=photoUrls.get(ref.id);if(!u){u=URL.createObjectURL(b);photoUrls.set(ref.id,u)}}if(gen!==photoGeneration||session?.uid!==uid||!el.isConnected||!guard())return;let img=document.createElement('img');img.src=u;img.alt='学生写真';el.replaceChildren(img);el.setAttribute('aria-label','学生写真')}catch(e){if(el.isConnected&&guard())el.title='写真を取得できませんでした'}}
let thumbObserver=null;
function startProfileRender(){thumbObserver?.disconnect();resetPhotoUrls();if(typeof IntersectionObserver==='function')thumbObserver=new IntersectionObserver(entries=>{for(let e of entries)if(e.isIntersecting){thumbObserver.unobserve(e.target);let info=e.target._photo;if(info)paintAvatar(e.target,info.ref,info.gen)}},{rootMargin:'100px'});}
function renderStudentName(td,g,r){td.replaceChildren();let wrap=document.createElement('div');wrap.className='student-name-wrap';let a=avatarBox(),label=document.createElement('span');label.textContent=r[2]||'—';wrap.append(a,label);td.append(wrap);let ref=photoRef(g,r);if(ref){a._photo={ref,gen:photoGeneration};if(thumbObserver)thumbObserver.observe(a);else queueMicrotask(()=>paintAvatar(a,ref,photoGeneration));}}
function normProfile(v){return String(v||'').normalize('NFKC').trim().replace(/\s+/g,' ').toUpperCase()}
// Read-only links: match normalized full name + school, globally unique on both sides.
// Never link by row number, name alone, or approximate spelling. Re-evaluate after imports/edits.
function linkStudents(r,s){
 if(s.kind==='school')return [];
 const name=normProfile(r[s.nameCol]), school=normProfile(r[s.schoolCol]);
 if(!name||!school)return [];
 return ['main','archive'].flatMap(g=>data[g].rows.map((row,i)=>({g,i,row})).filter(x=>normProfile(x.row[2])===name&&normProfile(x.row[1])===school));
}
function feeLink(t,i){
 const s=TUITION_SPECS[t],rows=data.tuition?.sheets[t]?.rows||[],rec=rows[i];
 if(!rec||s.kind==='school')return null;
 const matches=linkStudents(rec.values,s), n=normProfile(rec.values[s.nameCol]),school=normProfile(rec.values[s.schoolCol]);
 const duplicates=rows.filter(x=>normProfile(x.values[s.nameCol])===n&&normProfile(x.values[s.schoolCol])===school).length;
 return matches.length===1&&duplicates===1?matches[0]:null;
}
function profileTuition(r,g){
 const box=tel('section','profile-fees wide');box.append(tel('h3','','学費・貸借情報'));
 const n=normProfile(r[2]),school=normProfile(r[1]);
 let linked=0,review=0;
 TUITION_SPECS.forEach((s,t)=>{
  if(s.kind==='school')return;
  const rows=data.tuition?.sheets[t]?.rows||[];
  const candidates=rows.map((rec,i)=>({rec,i})).filter(x=>n&&normProfile(x.rec.values[s.nameCol])===n);
  if(!candidates.length)return;
  const match=candidates.filter(x=>{const l=feeLink(t,x.i);return l&&l.g===g&&rowEquals(l.row,r)});
  const section=tel('div','fee-linked-section');section.append(tel('h4','',s.label));
  if(match.length!==1){review+=candidates.length;section.append(tel('p','tuition-warning','要確認：同名候補 '+candidates.length+' 件。学校・本人情報を確認してください。金額は表示しません。'));}
  else{
   linked++;const {rec,i}=match[0],a=tuitionAmounts(rec.values,s),vals=tel('div','tuition-values');
   section.append(tel('p','sub','氏名・学校一致 · 照合候補（本人確認推奨）'));
   if(s.kind==='recovery')vals.append(tuitionValue('回収対象額',yen(a.target)),tuitionValue('回収済額',yen(a.paid)),tuitionValue('計算残高',yen(a.balance)),tuitionValue('原本残高',yen(a.source)));
   if(s.kind==='loan')vals.append(tuitionValue('貸借合計',yen(a.loan)));
   if(s.kind==='refund')vals.append(tuitionValue('返金予定額',yen(a.planned)),tuitionValue('返金済額',yen(a.paid)),tuitionValue('残額（計算）',yen(a.balance)));
   section.append(vals);
   if(a.status==='要確認')section.append(tel('p','tuition-warning','原本・計算値を確認してください。'));
   const b=tel('button','small','学費の詳細・編集');b.type='button';b.onclick=()=>{ $('editor').close();switchView('tuition');tuitionTab=t;tuitionPage=1;$('tuitionSearch').value=r[2];$('tuitionFilter').value='';renderTuition();openTuition(i);};section.append(b);
  }
  box.append(section);
 });
 if(!linked&&!review)box.append(tel('p','sub','一致する学費情報がありません。両方のExcelを取り込んでください。'));
 box.append(tel('p','sub',`照合候補 ${linked} シート · 要確認 ${review} 件。シート間の金額は合算しません。`));
 const b=tel('button','','学費・貸借を検索');b.type='button';b.onclick=()=>{$('editor').close();switchView('tuition');tuitionFind(r[2])};box.append(b);return box;
}
async function compressProfile(file){if(!file||file.size>20*1024*1024||!/^image\/(jpeg|png|webp|heic|heif)$/i.test(file.type))throw Error('20MB以下の対応画像（JPEG/PNG/WebP/HEIC）を選択してください。');let obj=URL.createObjectURL(file);try{let img=new Image();img.src=obj;await img.decode();let w=img.naturalWidth,h=img.naturalHeight;if(!w||!h||w*h>80000000)throw Error('画像が大きすぎます');let scale=Math.min(1,640/Math.max(w,h)),canvas=document.createElement('canvas');canvas.width=Math.max(1,Math.round(w*scale));canvas.height=Math.max(1,Math.round(h*scale));let ctx=canvas.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.drawImage(img,0,0,canvas.width,canvas.height);let blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/jpeg',.82));if(!blob||blob.size>1024*1024)throw Error('写真を変換できません');return blob}finally{URL.revokeObjectURL(obj)}}
function showProfileImage(ref){if(!ref)return;const dlg=$('photoViewer'),a=$('photoLarge');a.replaceChildren();a.textContent='読み込み中…';dlg.showModal();let gen=photoGeneration;paintAvatar(a,ref,gen,()=>dlg.open)}
function profilePanel(g,i,r){let box=tel('section','profile-panel wide'),identity=tel('div','profile-identity'),a=avatarBox(true),info=tel('div','profile-person');info.append(tel('h3','',r[2]),tel('p','sub',[r[1],r[g==='main'?4:5],g==='main'?r[0]:''].filter(Boolean).join(' · ')));identity.append(a,info);box.append(identity);let ref=photoRef(g,r),eligible=uniqueRecord(data,g,r),gen=++profileGeneration;let note=tel('p','sub',eligible?'写真は非公開クラウドに保存されます。許可のある写真のみ登録してください。':'同一の学生情報が複数あるため写真登録できません。');let actions=tel('div','profile-actions');let pick=tel('input');pick.type='file';pick.accept='image/jpeg,image/png,image/webp,image/heic,image/heif';pick.hidden=true;let camera=pick.cloneNode();camera.setAttribute('capture','environment');let add=tel('button','',ref?'写真を変更':'写真を追加'),cam=tel('button','','カメラ撮影'),zoom=tel('button','','拡大'),del=tel('button','danger','写真を削除');for(let b of [add,cam,zoom,del])b.type='button';add.disabled=cam.disabled=!eligible;zoom.disabled=del.disabled=!ref;add.onclick=()=>pick.click();cam.onclick=()=>camera.click();zoom.onclick=()=>showProfileImage(ref);a.onclick=()=>{if(ref)showProfileImage(ref)};actions.append(add,cam,zoom,del,pick,camera);box.append(actions,note);
 async function change(file,remove=false){if(profileBusy||!session||!eligible)return;let uid=session.uid;let newId=null;let locked=[];try{if(!rowEquals(data[g].rows[i],r)||!rowEquals(data[g].headers.map((_,j)=>$('field'+j).value),r))throw Error('先に学生情報の変更を保存してください。');if(!remove&&!file)return;if(remove&&!confirm('写真をクラウドから削除しますか？'))return;if(!remove&&!confirm('許可された学生写真を登録しますか？'))return;profileBusy=true;locked=Array.from($('editform').querySelectorAll('button,input,textarea')).map(el=>[el,el.disabled]);locked.forEach(([el])=>el.disabled=true);note.textContent='処理中…';await queue;if(dirty||conflict||session?.uid!==uid)throw Error('先にデータを同期してください。');let old=photoRef(g,r);if(!remove){let blob=await compressProfile(file);newId=crypto.randomUUID();await photoFetch('POST',newId,blob)}if(session?.uid!==uid||!rowEquals(data[g].rows[i],r)||!uniqueRecord(data,g,r))throw Error('学生情報が変更されました');data.profilePhotos=photoRefs().filter(p=>p.id!==old?.id);if(newId)data.profilePhotos.push({id:newId,group:g,row:r.slice()});save();await queue;if(dirty||conflict)throw Error('写真の紐付けを保存できません。バックアップし最新データを確認してください。');let cleanupFailed=false;if(old)try{await photoFetch('DELETE',old.id)}catch(e){cleanupFailed=true}if(cleanupFailed)toast('旧写真を削除できません。管理者がStorageで確認してください。');$('editor').close();render();openEditor(i);if(!cleanupFailed)toast(remove?'写真を削除しました':'写真を保存しました');}catch(e){note.textContent=e.message||'写真処理に失敗しました';if(newId&&!photoRefs().some(p=>p.id===newId)&&session?.uid===uid)try{await photoFetch('DELETE',newId)}catch{note.textContent+='（管理者がStorageを確認してください）'}}finally{profileBusy=false;locked.forEach(([el,was])=>el.disabled=was)}}
 pick.onchange=()=>{let f=pick.files[0];pick.value='';change(f)};camera.onchange=()=>{let f=camera.files[0];camera.value='';change(f)};del.onclick=()=>change(null,true);queueMicrotask(()=>paintAvatar(a,ref,photoGeneration,()=>gen===profileGeneration&&$('editor').open));return box}
function initProfiles(){$('editor').addEventListener('cancel',e=>{if(profileBusy)e.preventDefault()});$('editor').addEventListener('close',()=>{if(!$('editor').open){profileGeneration++;$('profileFields').replaceChildren()}});$('photoViewer').addEventListener('close',()=>{$('photoLarge').replaceChildren()});$('photoClose').onclick=()=>$('photoViewer').close()}
