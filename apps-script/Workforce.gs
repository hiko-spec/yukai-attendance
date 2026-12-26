// v1.6：所有入口均經原有 LINE 驗證、啟用名單與 ScriptLock。
const WF_HEADERS=['事件ID','建立時間','管理員ID','種類','月份','資料JSON'];
const WF_ROSTER_ID='1N_jXwpBkhyhlvoN-4IUEWxHdOFtfx4n9GQ49LeXqsRU';
const WF_CYCLE_START='2027-01-01';
function wfCycle_(date){
 if(typeof date!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('週期查詢日期不正確。');
 const start=Date.parse(WF_CYCLE_START+'T00:00:00Z'),day=Date.parse(date+'T00:00:00Z');
 if(!Number.isFinite(day)||new Date(day).toISOString().slice(0,10)!==date)throw Error('週期查詢日期不正確。');
 const index=Math.floor((day-start)/86400000/28),from=start+index*28*86400000;
 return {number:index+1,start:new Date(from).toISOString().slice(0,10),end:new Date(from+27*86400000).toISOString().slice(0,10),configuredStart:WF_CYCLE_START,beforeStart:day<start};
}
const WF_ORDER=['Kiwi','Connie','Jeremy','Marco','Daji','Haku','Hiko'];
const WF_ALIASES={'齊偉':'Kiwi','李妤柔':'Connie','李哲寬':'Jeremy','區皓然':'Marco','詹喆安':'Daji','大吉':'Daji','王柏元':'Haku','陳彥穎':'Hiko','陳彦穎':'Hiko','Hauku':'Haku'};
function setupWorkforce(){
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{const ss=SpreadsheetApp.openById(SPREADSHEET_ID);let s=ss.getSheetByName('人事事件');
 if(!s){s=ss.insertSheet('人事事件');s.getRange(1,1,1,WF_HEADERS.length).setValues([WF_HEADERS]);s.setFrozenRows(1);s.getRange('E:E').setNumberFormat('@');}
 wfLoad_(ss);
 }finally{lock.releaseLock();}
 setupCompTime();
}
function wfMonth_(v){if(typeof v!=='string'||!/^20\d\d-(0[1-9]|1[0-2])$/.test(v))throw Error('月份格式不正確。');return v;}
function wfAlias_(s){s=String(s).trim();return WF_ALIASES[s]||WF_ORDER.find(n=>n.toLowerCase()===s.toLowerCase())||s;}
function wfDays_(m){return new Date(Number(m.slice(0,4)),Number(m.slice(5)),0).getDate();}
function wfNum_(v,label){if(typeof v!=='number'||!Number.isFinite(v)||v<0||v>10000000)throw Error(label+'必須為非負金額。');return v;}
function wfLoad_(ss){const s=requireSheet_(ss,'人事事件'),r=s.getDataRange().getValues();
 if(WF_HEADERS.some((h,i)=>r[0][i]!==h))throw Error('人事事件欄位不符。');
 const events=r.slice(1).filter(r=>r[0]).map(r=>({id:String(r[0]),actor:String(r[2]),kind:String(r[3]),month:String(r[4]),data:JSON.parse(String(r[5]))}));
 if(new Set(events.map(e=>e.id)).size!==events.length)throw Error('人事事件ID重複。');return {s,events};}
function wfLatest_(ev,kind,month){return ev.filter(e=>e.kind===kind&&e.month===month).slice(-1)[0]||null;}
function wfVersion_(ev,kind,month){const e=wfLatest_(ev,kind,month);return e?e.id:'';}
function wfEmployees_(ss){return requireSheet_(ss,'員工名單').getDataRange().getValues().slice(1).filter(r=>r[0]&&r[2]==='啟用').map(r=>({uid:String(r[0]),name:wfAlias_(r[1])}));}
function wfSchedule_(input,employees){
 const month=wfMonth_(input.month),days=wfDays_(month),list=input.schedule;
 if(!Array.isArray(list)||list.length!==days)throw Error('班表須包含當月每一天。');
 const members=employees.filter(e=>WF_ORDER.includes(e.name));
 if(members.length!==7||new Set(members.map(e=>e.name)).size!==7)throw Error('啟用員工須唯一對應七位班表人員，請先確認員工名單。');
 return list.map((r,i)=>{
  const date=month+'-'+String(i+1).padStart(2,'0');if(r.date!==date)throw Error('班表日期不連續。');
  const staff=WF_ORDER.map(name=>{
   const x=(r.staff||[]).find(e=>e.name===name);if(!x||!['早班','晚班','休','生日假','事假'].includes(x.shift))throw Error('班別有空白或無法辨認。');
   if(!['未分類','工作日','休息日','例假','國定假日','有薪假','事假'].includes(x.dayType))throw Error('法定日別不正確。');
   return {uid:members.find(e=>e.name===name).uid,name,shift:x.shift,dayType:x.dayType};
  });return {date,staff};
 });
}
function wfImport_(month){
 const [y,m]=month.split('-').map(Number),book=SpreadsheetApp.openById(WF_ROSTER_ID),tab=book.getSheetByName(y+'年'+m+'月班表');
 if(!tab)throw Error('找不到指定月份的 Google 班表分頁。');
 const r=tab.getRange(8,1,wfDays_(month)+1,9).getDisplayValues(),heads=r[0].slice(2).map(wfAlias_);
 if(new Set(heads).size!==7||WF_ORDER.some(n=>!heads.includes(n)))throw Error('來源班表人名欄位不符。');
 return r.slice(1).map((row,i)=>{
 if(row[0]!==m+'/'+(i+1))throw Error('來源日期順序不符。');
 return {date:month+'-'+String(i+1).padStart(2,'0'),staff:WF_ORDER.map(name=>({name,shift:row[heads.indexOf(name)+2],dayType:'未分類'}))};
 });
}
function wfOTPay_(minutes,kind,base){
 if(!Number.isInteger(minutes)||minutes<0)throw Error('加班分鐘不正確。');const h=base/240;
 if(kind==='工作日'){
  if(minutes>240)throw Error('平日超過四小時，須人工核對特殊情形。');
  return h*(Math.min(minutes,120)*4/3+Math.max(0,minutes-120)*5/3)/60;
 }
 if(kind==='休息日'){
  if(minutes>720)throw Error('休息日超過十二小時，須人工核對。');
  return h*(Math.min(minutes,120)*4/3+Math.max(0,Math.min(minutes-120,360))*5/3+Math.max(0,minutes-480)*8/3)/60;
 }
 throw Error('加班日別須由主管確認；國定假日、例假另以有依據的調整項目處理。');
}
function wfPayroll_(input,ss,ev){
 const month=wfMonth_(input.month),otMonth=wfMonth_(input.otMonth),employees=wfEmployees_(ss);
 const prev=new Date(month+'-01T12:00:00+08:00');prev.setUTCMonth(prev.getUTCMonth()-1);
 if(otMonth!==prev.toISOString().slice(0,7))throw Error('本版加班與獎金於次月發放，所屬月份須為前一月。');
 if(input.verified!==true)throw Error('請先核對班表日別、實際出勤、補休及薪資設定。');
 const schedule=wfLatest_(ev,'班表發布',otMonth);if(!schedule)throw Error('加班月份尚未發布班表，無法確認日別。');
 const overtime=overtimeSheet_(ss).getDataRange().getValues().slice(1).filter(r=>r[0]&&String(r[9])==='已核准');
 const comp=compLoad_(ss).events,states=compState_(comp);let issues=[];
 const staff=(input.profiles||[]).map(p=>{
  const employee=employees.find(e=>e.uid===p.uid);if(!employee)throw Error('找不到啟用員工。');
  ['fixed','otBase','labor','health','tax','supplement','pension','bonus','paidFixed'].forEach(k=>wfNum_(p[k],k));
  if(p.paidFixed>p.fixed)throw Error('本月固定應發不得大於約定固定月薪。');
  const daily={},sourceIds=[];
  overtime.filter(r=>String(r[2])===p.uid).forEach(r=>{
   const norm=overtimeSegments_(JSON.parse(String(r[14])));
   const segments=norm.parsed.filter(s=>s.start.slice(0,7)===otMonth||s.end.slice(0,7)===otMonth);
   if(!segments.length)return;
   if(norm.parsed.some(s=>s.start.slice(0,10)!==s.end.slice(0,10))||norm.minutes!==Number(r[7])){issues.push(employee.name+'：加班 '+r[0]+' 跨日或時數不一致，須另行核對。');return;}
   sourceIds.push(String(r[0]));
   const credit=states.find(c=>c.type==='CREDIT'&&c.d.overtimeId===String(r[0])&&c.status!=='已退回');
   if(credit){
    if(credit.status==='待審核'){issues.push(employee.name+'：轉補休尚待審核 '+r[0]);return;}
    const g=compGrants_(comp,p.uid).find(g=>g.id===credit.id);
    // 已結清紀錄避免再次付款；尚未到期額度留在補休帳。
    if(g&&g.remaining>0&&g.d.expiresMs<Date.now())issues.push(employee.name+'：補休到期餘額 '+g.remaining+' 分鐘，須依原工資標準另列結清金額並登記。');
    return;
   }
   segments.filter(s=>s.start.slice(0,7)===otMonth).forEach(s=>{
    const date=s.start.slice(0,10);daily[date]=(daily[date]||0)+s.minutes;
   });
  });
  let otExact=0;const otLines=[];
  const special=(p.specialPayments||[]).map(x=>{
   if(typeof x.date!=='string'||!new RegExp('^'+otMonth+'-\\d{2}$').test(x.date)||!x.reason||typeof x.reason!=='string'||x.reason.length>200)throw Error('特殊日工資須填日期及計算依據。');
   wfNum_(x.amount,'特殊日工資');return x;
  });
  if(new Set(special.map(x=>x.date)).size!==special.length)throw Error('特殊日日期重複。');
  Object.keys(daily).sort().forEach(date=>{
   const day=schedule.data.schedule.find(r=>r.date===date),entry=day&&day.staff.find(e=>e.uid===p.uid);
   const manual=special.find(x=>x.date===date);
   if(manual){otExact+=manual.amount;otLines.push({date,dayType:'人工核對：'+manual.reason,minutes:daily[date],amount:manual.amount});return;}
   try{const amount=Math.ceil(wfOTPay_(daily[date],entry?entry.dayType:'未分類',p.otBase)-1e-9);otExact+=amount;otLines.push({date,dayType:entry.dayType,minutes:daily[date],amount});}catch(e){issues.push(employee.name+' '+date+'：'+e.message);}
  });
  schedule.data.schedule.forEach(day=>{
   const entry=day.staff.find(e=>e.uid===p.uid);
   if(entry&&['國定假日','例假'].includes(entry.dayType)&&['早班','晚班'].includes(entry.shift)&&!special.some(x=>x.date===day.date))issues.push(employee.name+' '+day.date+'：'+entry.dayType+'排班出勤，請核對實際出勤後填入特殊日追加工資與依據。');
  });
  special.filter(x=>!Object.prototype.hasOwnProperty.call(daily,x.date)).forEach(x=>{otExact+=x.amount;otLines.push({date:x.date,dayType:'人工核對：'+x.reason,minutes:0,amount:x.amount});});
  const adjustments=(p.adjustments||[]).map(x=>{
   if(!x.reason||typeof x.reason!=='string'||x.reason.length>200||typeof x.amount!=='number'||!Number.isFinite(x.amount)||Math.abs(x.amount)>10000000)throw Error('調整項目須有原因及有效金額。');return {reason:x.reason,amount:x.amount};
  });
  const ot=Math.round(otExact),adjustment=adjustments.reduce((v,x)=>v+x.amount,0),deductions=p.labor+p.health+p.tax+p.supplement+p.pension;
  return {uid:p.uid,name:employee.name,month,otMonth,fixed:p.fixed,paidFixed:p.paidFixed,bonus:p.bonus,ot,otLines,sourceIds,adjustments,labor:p.labor,health:p.health,tax:p.tax,supplement:p.supplement,pension:p.pension,gross:p.paidFixed+p.bonus+ot+adjustment,deductions,net:p.paidFixed+p.bonus+ot+adjustment-deductions};
 });
 if(staff.length!==7||new Set(staff.map(s=>s.uid)).size!==7)throw Error('請提供七位員工的唯一薪資設定。');
 return {staff,issues,sourceScheduleId:schedule.id,compEventCount:comp.length,otMonth};
}
function wfDispatch_(input,uid,name,isAdmin,ss){
 const month=wfMonth_(input.month),load=wfLoad_(ss),ev=load.events;
 if(input.action==='wfView'){
  const schedule=wfLatest_(ev,'班表發布',month),salary=wfLatest_(ev,'薪資發布',month);
  return {ok:true,cycle:wfCycle_(month+'-01'),schedule:schedule?schedule.data.schedule:[],payslip:salary?salary.data.staff.find(p=>p.uid===uid)||null:null};
 }
 if(!isAdmin)throw Error('只有管理員可進行此操作。');
 const employees=wfEmployees_(ss);
 if(input.action==='wfAdmin')return {ok:true,employees,roster:wfLatest_(ev,'班表草稿',month),published:wfLatest_(ev,'班表發布',month),payroll:wfLatest_(ev,'薪資草稿',month),salary:wfLatest_(ev,'薪資發布',month)};
 if(input.action==='wfImport')return {ok:true,schedule:wfImport_(month)};
 if(input.action==='wfCalculate')return {ok:true,result:wfPayroll_(input,ss,ev)};
 const id=compUuid_(input.requestId),signature=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,compSignature_(input))),old=ev.find(e=>e.id===id);
 if(old){if(old.actor!==uid||old.data.signature!==signature)throw Error('操作編號重複且內容不符。');return {ok:true,message:'同一筆操作已完成。'};}
 let kind,data;
 if(input.action==='wfRosterSave'){
  if(input.baseVersion!==wfVersion_(ev,'班表草稿',month))throw Error('班表已被更新，請重新讀取。');
  kind='班表草稿';data={schedule:wfSchedule_(input,employees)};
 }else if(input.action==='wfRosterPublish'){
  const draft=wfLatest_(ev,'班表草稿',month);if(!draft||draft.id!==input.baseVersion)throw Error('草稿已變更，請重新讀取。');
  kind='班表發布';data={schedule:draft.data.schedule,draftId:draft.id};
 }else if(input.action==='wfPayrollSave'){
  if(input.baseVersion!==wfVersion_(ev,'薪資草稿',month))throw Error('薪資草稿已更新，請重新讀取。');
  kind='薪資草稿';data={profiles:input.profiles,result:wfPayroll_(input,ss,ev),otMonth:input.otMonth};
 }else if(input.action==='wfPayrollPublish'){
  const draft=wfLatest_(ev,'薪資草稿',month);if(!draft||draft.id!==input.baseVersion)throw Error('薪資草稿已更新。');
  const result=wfPayroll_({month,otMonth:draft.data.otMonth,profiles:draft.data.profiles,verified:input.verified},ss,ev);
  if(result.issues.length)throw Error('尚有待核對事項，不能發布薪資。');
  if(JSON.stringify(result)!==JSON.stringify(draft.data.result))throw Error('加班或補休資料已有變更，請重新試算並儲存。');
  kind='薪資發布';data={staff:result.staff,draftId:draft.id};
 }else throw Error('不支援的操作。');
 data.signature=signature;
 const encoded=JSON.stringify(data);if(encoded.length>45000)throw Error('資料超過儲存上限，請縮短調整說明。');
 load.s.appendRow([id,new Date(),uid,kind,month,encoded]);SpreadsheetApp.flush();
 return {ok:true,message:kind+'已儲存。',version:id};
}
