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
