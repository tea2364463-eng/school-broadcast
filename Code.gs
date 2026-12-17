/** 校内放送 連絡板 — 学校のGoogle Workspace内で使用。 */
const SB_BOOK_='SCHOOL_BROADCAST_BOOK';
const SB_OWNER_='SCHOOL_BROADCAST_OWNER';
const SB_TZ_='Asia/Tokyo';
const SB_RECORDS_='放送情報';
const SB_MEMBERS_='利用者';
const SB_HEADERS_={
  '放送情報':['日付','給食','献立','ボール貸し出し','その他の連絡','更新日時','版'],
  '利用者':['学校メールアドレス','役割']
};
const SB_ROLE_={'生徒会':{write:true,read:false},'放送部':{write:false,read:true},'両方':{write:true,read:true}};
const SB_MAX_RECORDS_=4000;
const SB_MAX_MEMBERS_=500;

function doGet(){
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('校内放送 連絡板')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

/** 初期設定：管理するスプレッドシートからApps Scriptを開き、教員が実行。 */
function setupSchoolBroadcast(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const owner=sbEmail_(Session.getEffectiveUser().getEmail());
  if(!book||!owner)throw new Error('管理用スプレッドシートのApps Scriptエディタを、管理する学校アカウントで開いてください。');
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const props=PropertiesService.getScriptProperties();
    const current=props.getProperty(SB_BOOK_), configured=props.getProperty(SB_OWNER_);
    if(current&&current!==book.getId())throw new Error('別の管理用シートが設定されています。');
    if(configured&&configured!==owner)throw new Error('初期設定に使った学校アカウントで実行してください。');
    Object.keys(SB_HEADERS_).forEach(name=>{
      const tab=book.getSheetByName(name);
      if(tab&&tab.getLastRow())sbCheckHeader_(tab,name);
    });
    Object.keys(SB_HEADERS_).forEach(name=>{
      const tab=book.getSheetByName(name)||book.insertSheet(name), head=SB_HEADERS_[name];
      if(tab.getLastRow())return;
      tab.getRange(1,1,1,head.length).setValues([head]).setFontWeight('bold').setBackground('#dceaf4');
      tab.setFrozenRows(1);
      if(name===SB_RECORDS_){
        tab.setColumnWidth(3,280);tab.setColumnWidth(5,340);
        tab.getRange('A:A').setNumberFormat('@');
      }else tab.setColumnWidth(1,300);
    });
    SpreadsheetApp.flush();
    props.setProperties({[SB_BOOK_]:book.getId(),[SB_OWNER_]:owner});
  }finally{lock.releaseLock();}
}
function sbEmail_(x){return String(x??'').trim().toLowerCase();}
function sbToday_(){return Utilities.formatDate(new Date(),SB_TZ_,'yyyy-MM-dd');}
function sbCheckHeader_(tab,name){
  const expected=SB_HEADERS_[name];
  const actual=tab.getRange(1,1,1,expected.length).getValues()[0];
  if(!expected.every((x,i)=>x===String(actual[i]??'').trim()))
    throw new Error('管理用シートの見出しを確認してください。');
}
function sbRecords_(book){
  const tab=book.getSheetByName(SB_RECORDS_);
  if(!tab)throw new Error('管理用シートが見つかりません。');
  sbCheckHeader_(tab,SB_RECORDS_);
  const rows=tab.getLastRow()-1;
  if(rows>SB_MAX_RECORDS_)throw new Error('登録件数の上限に達しています。');
  return tab;
}
function sbAccess_(){
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty(SB_BOOK_);
  if(!id)return {error:'教員による初期設定がまだ完了していません。'};
  let email='';
  try{email=sbEmail_(Session.getActiveUser().getEmail());}catch(ignore){}
  if(!email)return {error:'学校アカウントを確認できません。学校のGoogleアカウントで開いてください。続く場合は先生に連絡してください。'};
  const book=SpreadsheetApp.openById(id);
  if(email===props.getProperty(SB_OWNER_))return {book,write:true,read:true,label:'教員'};
  const tab=book.getSheetByName(SB_MEMBERS_);
  if(!tab)throw new Error('管理用シートが見つかりません。');
  sbCheckHeader_(tab,SB_MEMBERS_);
  const count=tab.getLastRow()-1;
  if(count>SB_MAX_MEMBERS_)throw new Error('利用者の登録件数を確認してください。');
  const rows=count>0?tab.getRange(2,1,count,2).getValues():[];
  const matches=rows.filter(row=>sbEmail_(row[0])===email);
  const label=matches.length===1?String(matches[0][1]??'').trim():'';
  if(!Object.prototype.hasOwnProperty.call(SB_ROLE_,label))return {error:'このアカウントは利用者に登録されていません。担当の先生に確認してください。'};
  return {book,...SB_ROLE_[label],label};
}
function sbDay_(value){
  if(typeof value!=='string'||!/^(20\d{2})-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(value))return false;
  const day=new Date(value+'T00:00:00Z');
  return !Number.isNaN(day.getTime())&&day.toISOString().slice(0,10)===value;
}
function sbDateKey_(value){
  return value instanceof Date?Utilities.formatDate(value,SB_TZ_,'yyyy-MM-dd'):String(value??'').trim();
}
function sbFind_(tab,date){
  const count=tab.getLastRow()-1;
  const dates=count>0?tab.getRange(2,1,count,1).getValues():[];
  const out=[];
  dates.forEach(([v],i)=>{if(sbDateKey_(v)===date)out.push(i+2);});
  if(out.length>1)throw new Error('日付が重複しています。');
  return out[0]||0;
}
function sbRecord_(row,date){
  if(!row)return {date,lunch:'',menu:'',balls:'',notice:'',updated:'',version:''};
  return {date,lunch:String(row[1]??''),menu:String(row[2]??''),balls:String(row[3]??''),
    notice:String(row[4]??''),updated:row[5] instanceof Date?Utilities.formatDate(row[5],SB_TZ_,'yyyy-MM-dd HH:mm'):String(row[5]??''),version:String(row[6]??'')};
}
function sbScript_(r){
  const missing=[];
  if(r.lunch!=='none'&&(r.lunch!=='menu'||!r.menu.trim()))missing.push('給食');
  if(!['yes','no'].includes(r.balls))missing.push('ボール貸し出し');
  const noticeLines=r.notice.trim()?r.notice.split(/\n\s*\n/).map(x=>x.trim()).filter(Boolean):[];
  if(missing.length)return {ready:false,missing,lines:[],noticeLines};
  const menu=r.menu.split(/\n+/).map(x=>x.trim()).filter(Boolean).join('、');
  const lines=['給食と昼休みについてお知らせします。',
    r.lunch==='none'?'今日は給食はありません。':'今日の給食は、'+menu+'です。',
    r.balls==='yes'?'昼休みは、ボールの貸し出しを行います。':'昼休みのボールの貸し出しはありません。'];
  lines.push(...noticeLines);
  return {ready:true,missing:[],lines,noticeLines};
}
function sbReply_(access,row,date){
  const rec=sbRecord_(row,date);
  return {ok:true,today:sbToday_(),date,role:access.label,canWrite:access.write,canRead:access.read,
    record:access.write?rec:null,script:access.read?sbScript_(rec):null,updated:rec.updated};
}
function getSchoolBroadcast(date){
  try{
    const access=sbAccess_();if(access.error)return {ok:false,denied:true,error:access.error};
    const wanted=date||sbToday_();
    if(!sbDay_(wanted))return {ok:false,error:'日付を確認してください。'};
    const tab=sbRecords_(access.book),index=sbFind_(tab,wanted);
    return sbReply_(access,index?tab.getRange(index,1,1,7).getValues()[0]:null,wanted);
  }catch(error){return {ok:false,error:'情報を取得できませんでした。再読み込みしても続く場合は、先生に連絡してください。'};}
}
function sbInput_(change){
  if(!change||!sbDay_(change.date)||typeof change.version!=='string'||
    !['','menu','none'].includes(change.lunch)||!['','yes','no'].includes(change.balls))return null;
  const txt=(x,max)=>typeof x==='string'&&x.trim().length<=max&&!/^[\s]*[=]/.test(x)?x.trim().replace(/\r\n?/g,'\n'):null;
  const menu=txt(change.menu,400),notice=txt(change.notice,1000);
  if(menu===null||notice===null)return null;
  return {...change,menu:change.lunch==='none'?'':menu,notice};
}
function saveSchoolBroadcast(change){
  const lock=LockService.getScriptLock();let locked=false;
  try{
    lock.waitLock(15000);locked=true;
    const access=sbAccess_();
    if(access.error||!access.write)return {ok:false,denied:!!access.error,error:'登録は、生徒会または担当教員の学校アカウントで行ってください。'};
    const clean=sbInput_(change);
    if(!clean)return {ok:false,error:'入力内容を確認してください。数式として始まる入力は登録できません。'};
    const tab=sbRecords_(access.book), index=sbFind_(tab,clean.date);
    const current=index?tab.getRange(index,1,1,7):null;
    const previous=current?current.getValues()[0]:null;
    if(sbRecord_(previous,clean.date).version!==clean.version)
      return {ok:false,stale:true,error:'別の担当者がこの日の情報を更新しました。入力を控えてから、最新の内容を確認してください。'};
    if(current&&current.getFormulas()[0].some(Boolean))return {ok:false,error:'管理用シートに数式があるため上書きできません。先生に連絡してください。'};
    if(!current&&tab.getLastRow()-1>=SB_MAX_RECORDS_)return {ok:false,error:'登録件数の上限です。先生に連絡してください。'};
    const dest=index||tab.getLastRow()+1;
    if(dest>tab.getMaxRows())tab.insertRowsAfter(tab.getMaxRows(),1);
    const range=current||tab.getRange(dest,1,1,7);
    const row=[clean.date,clean.lunch,clean.menu,clean.balls,clean.notice,new Date(),Utilities.getUuid()];
    try{range.setValues([row]);SpreadsheetApp.flush();}
    catch(error){
      try{if(previous)range.setValues([previous]);else range.clearContent();SpreadsheetApp.flush();}
      catch(rollback){return {ok:false,stale:true,error:'保存状態を確認できません。最新の内容を確認してください。'};}
      return {ok:false,error:'保存できませんでした。入力は画面に残っています。'};
    }
    return sbReply_(access,row,clean.date);
  }catch(error){return {ok:false,error:'保存できませんでした。時間をおいて再試行してください。'};}
  finally{if(locked)lock.releaseLock();}
}
