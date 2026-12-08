// 在 Google 試算表的 Apps Script 中貼入。先手動執行 setup()，再部署 Web App。
function setup(){
 const props=PropertiesService.getScriptProperties();
 if(!props.getProperty('DB_ID'))props.setProperty('DB_ID',SpreadsheetApp.getActiveSpreadsheet().getId());
 if(!props.getProperty('TEACHER_PASSWORD'))throw new Error('請先在專案設定 → 指令碼屬性新增 TEACHER_PASSWORD');
 const ss=SpreadsheetApp.openById(props.getProperty('DB_ID'));
 ['Members','Notes','Plans','Settings'].forEach((n,i)=>{
   if(!ss.getSheetByName(n)){let sh=ss.insertSheet(n);sh.appendRow([['class','seat','group','token'],['class','seat','group','hat','text'],['class','seat','plan'],['class','limit','unlocked']][i]);}
 });
}
function doGet(){return result({ok:true,data:{service:'health-advocacy-lab',version:1}})}
function result(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doPost(e){
 const p2=JSON.parse(e.postData.contents);if(String(p2.action||'').startsWith('team'))return teamPost(p2);
 let lock=LockService.getScriptLock();
 try{
 let p=JSON.parse(e.postData.contents);let c=String(p.cls),seat=String(p.seat),token=String(p.token||'');
 if(!/^(809|81[0-8])$/.test(c))throw Error('班級錯誤');
 let admin=p.action==='admin'||p.admin===true;
 let props=PropertiesService.getScriptProperties();
 if(admin&&(!props.getProperty('TEACHER_PASSWORD')||p.password!==props.getProperty('TEACHER_PASSWORD')))throw Error('教師密碼錯誤');
 if(!admin&&(!/^(?:[1-9]|[1-4][0-9]|50)$/.test(seat)||! /^[a-zA-Z0-9-]{20,80}$/.test(token)))throw Error('座號或登入資料錯誤');
 if(!['state','join','note','plan','admin'].includes(p.action))throw Error('不支援的操作');
 lock.waitLock(15000);
 const ss=SpreadsheetApp.openById(props.getProperty('DB_ID'));
 const sh={};['Members','Notes','Plans','Settings'].forEach(k=>sh[k]=ss.getSheetByName(k));
 function rows(k){return sh[k].getDataRange().getValues().slice(1).map((v,i)=>({v,i:i+2})).filter(r=>String(r.v[0])===c)}
 function remove(k,filter){rows(k).filter(r=>filter(r.v)).reverse().forEach(r=>sh[k].deleteRow(r.i))}
 // 將使用者輸入 JSON 化存放，避免試算表公式注入。
 function validText(t){if(typeof t!=='string'||!t.trim()||t.length>600)throw Error('請填寫1至600字');return t.trim()}
 function read(){let set=rows('Settings')[0];return {limit:set?Number(set.v[1]):8,unlocked:set?set.v[2]===true:false}}
 function setConfig(s){let r=rows('Settings')[0];if(r)sh.Settings.getRange(r.i,1,1,3).setValues([[c,s.limit,s.unlocked]]);else sh.Settings.appendRow([c,s.limit,s.unlocked])}
 let settings=read(),members=rows('Members'),m=members.find(r=>String(r.v[1])===seat),group=m&&m.v[3]===token?m.v[2]:null;
 if(p.action==='join'){
  if(admin)throw Error('不支援');
  if(!['A','B','C','D','F'].includes(p.group))throw Error('議題錯誤');
  if(m&&!group)throw Error('此座號已加入，請使用原裝置或請老師協助');
  if(group&&group!==p.group)throw Error('已加入其他組別，請老師協助');
  if(!m){if(members.filter(r=>r.v[2]===p.group).length>=settings.limit)throw Error('此組已滿');sh.Members.appendRow([c,seat,p.group,token]);group=p.group;}
 }
 if(p.action==='note'){
  if(!group||admin)throw Error('請先加入組別');
  if(!['white','red','yellow','black','green','blue'].includes(p.hat))throw Error('帽子錯誤');
  let text=JSON.stringify(validText(p.text)),r=rows('Notes').find(r=>String(r.v[1])===seat&&r.v[2]===group&&r.v[3]===p.hat);
  if(r)sh.Notes.getRange(r.i,5).setValue(text);else sh.Notes.appendRow([c,seat,group,p.hat,text]);
 }
 if(p.action==='plan'){
  if(!group||admin||!settings.unlocked)throw Error('尚未開放或未加入組別');
  if(!Array.isArray(p.plan)||p.plan.length!==8)throw Error('請完成所有欄位');
  let plan=JSON.stringify(p.plan.map(validText)),r=rows('Plans').find(r=>String(r.v[1])===seat);
  if(r)sh.Plans.getRange(r.i,3).setValue(plan);else sh.Plans.appendRow([c,seat,plan]);
 }
 if(p.action==='admin'){
  if(p.op==='limit'){if(!Number.isInteger(p.value)||p.value<1||p.value>50)throw Error('人數上限1至50');settings.limit=p.value;setConfig(settings)}
  else if(p.op==='unlock'){settings.unlocked=p.value===true;setConfig(settings)}
  else if(p.op==='reset'){['Members','Notes','Plans','Settings'].forEach(k=>remove(k,()=>true));settings=read()}
  else if(p.op==='remove'){['Members','Notes','Plans'].forEach(k=>remove(k,v=>String(v[1])===String(p.target)))}
  else throw Error('未知管理操作');
 }
 let all=rows('Members').map(r=>({seat:String(r.v[1]),group:r.v[2]}));
 let notes=rows('Notes').filter(r=>admin||(group&&(settings.unlocked||r.v[2]===group))).map(r=>({seat:String(r.v[1]),group:r.v[2],hat:r.v[3],text:JSON.parse(r.v[4])}));
 let plans={};rows('Plans').filter(r=>admin||(group&&String(r.v[1])===seat)).forEach(r=>plans[String(r.v[1])]=JSON.parse(r.v[2]));
 return result({ok:true,data:{members:all,notes,plans,group,limit:settings.limit,unlocked:settings.unlocked}});
 }catch(e){return result({ok:false,error:String(e.message||e)})}finally{if(lock.hasLock())lock.releaseLock()}
}


// V2: team-based classroom workflow. Legacy sheets are not modified.
function teamPost(p){
 let lock=null;
 try{
  const c=String(p.cls||''); if(!/^(809|81[0-8])$/.test(c))throw Error('班級錯誤');
  const actions=['teamState','teamRegister','teamSave','teamAdmin'];
  if(!actions.includes(p.action))throw Error('未知操作');
  const props=PropertiesService.getScriptProperties();
  const admin=p.action==='teamAdmin'||p.admin===true;
  if(admin&&(!props.getProperty('TEACHER_PASSWORD')||p.password!==props.getProperty('TEACHER_PASSWORD')))throw Error('教師密碼錯誤');
  const token=String(p.token||'');
  if(!admin&&!/^[a-zA-Z0-9-]{20,80}$/.test(token))throw Error('登入資料錯誤');
  const write=p.action!=='teamState';
  if(write){lock=LockService.getScriptLock();if(!lock.tryLock(8000))throw Error('系統忙碌，請稍後再儲存');}
  const ss=SpreadsheetApp.openById(props.getProperty('DB_ID'));
  function sheet(n,h){let s=ss.getSheetByName(n);if(!s&&write){s=ss.insertSheet(n);s.appendRow(h);}return s;}
  const sh=sheet('TeamsV2',['class','topic','token','data','updated']);
  const cfg=sheet('TeamSettingsV2',['class','unlocked']);
  function rows(s){return s?s.getDataRange().getValues().slice(1).map((v,i)=>({v,i:i+2})).filter(r=>String(r.v[0])===c):[];}
  let teams=rows(sh).map(r=>({i:r.i,topic:String(r.v[1]),token:String(r.v[2]),data:JSON.parse(r.v[3])}));
  let setting=rows(cfg)[0], unlocked=!!setting&&setting.v[1]===true;
  const allowed=['A','B','C','D','F'], hats=['white','red','yellow','black','green','blue'];
  let own=teams.find(t=>t.token===token);
  function clean(t,max,required){if(typeof t!=='string'||t.length>max||(required&&!t.trim()))throw Error('內容格式或長度錯誤');return t.trim();}
  function save(t){const values=[c,t.topic,t.token,JSON.stringify(t.data),new Date()];if(t.i)sh.getRange(t.i,1,1,5).setValues([values]);else{sh.appendRow(values);t.i=sh.getLastRow();teams.push(t);}}
  if(p.action==='teamRegister'){
   if(admin)throw Error('不支援操作');
   const name=clean(p.name,30,true), topic=String(p.topic||'');
   if(!allowed.includes(topic))throw Error('議題錯誤');
   if(!Array.isArray(p.seats)||p.seats.length<1||p.seats.length>50)throw Error('請輸入組員座號');
   const seats=p.seats.map(String);
   if(seats.some(s=>!/^(?:[1-9]|[1-4][0-9]|50)$/.test(s))||new Set(seats).size!==seats.length)throw Error('組員座號須為1至50且不可重複');
   if(own){if(own.topic!==topic||own.data.name!==name||JSON.stringify(own.data.seats)!==JSON.stringify(seats))throw Error('本裝置已登記小組，請重新登入');}
   else{
    if(teams.some(t=>t.topic===topic))throw Error('此議題已被其他小組選擇');
    if(teams.some(t=>t.data.name===name))throw Error('組名已被使用');
    if(teams.some(t=>t.data.seats.some(s=>seats.includes(s))))throw Error('已有組員座號登記於其他小組');
    own={topic,token,data:{name,seats,notes:{},plan:[],submitted:false,planSubmitted:false}};save(own);
   }
  }
  if(p.action==='teamSave'){
   if(admin||!own)throw Error('請先登記小組');
   if(p.kind==='notes'){
    if(!p.notes||typeof p.notes!=='object')throw Error('分析資料錯誤');
    let notes={};hats.forEach(h=>{notes[h]=clean(p.notes[h]||'',600,false)});
    if(p.submit&&hats.some(h=>!notes[h]))throw Error('請完成六頂帽子的內容');
    own.data.notes=notes;own.data.submitted=p.submit===true;save(own);
   }else if(p.kind==='plan'){
    if(!unlocked||!own.data.submitted)throw Error('尚未開放方案設計或六帽未提交');
    if(!Array.isArray(p.plan)||p.plan.length!==8)throw Error('方案資料錯誤');
    own.data.plan=p.plan.map(t=>clean(t,600,p.submit===true));own.data.planSubmitted=p.submit===true;save(own);
   }else throw Error('未知儲存類型');
  }
  if(p.action==='teamAdmin'){
   if(p.op==='unlock'){unlocked=p.value===true;if(setting)cfg.getRange(setting.i,1,1,2).setValues([[c,unlocked]]);else cfg.appendRow([c,unlocked]);}
   else if(p.op==='remove'){let t=teams.find(t=>t.topic===p.topic);if(t){sh.deleteRow(t.i);teams=teams.filter(x=>x!==t);}}
   else if(p.op==='reset'){teams.slice().reverse().forEach(t=>sh.deleteRow(t.i));if(setting)cfg.deleteRow(setting.i);teams=[];unlocked=false;}
   else throw Error('未知管理操作');
  }
  function summary(t){return {topic:t.topic,name:t.data.name,seats:t.data.seats,progress:hats.filter(h=>String(t.data.notes[h]||'').trim()).length,submitted:t.data.submitted,planSubmitted:t.data.planSubmitted};}
  function full(t){return Object.assign(summary(t),{notes:t.data.notes,plan:t.data.plan});}
  return result({ok:true,data:{version:2,unlocked,occupied:teams.map(t=>t.topic),own:own?full(own):null,teams:admin?teams.map(full):unlocked&&own&&own.data.submitted?teams.filter(t=>t.data.submitted).map(full):[]}});
 }catch(e){return result({ok:false,error:String(e.message||e)})}finally{if(lock&&lock.hasLock())lock.releaseLock();}
}
