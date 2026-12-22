/** 校内放送 連絡板 — 学校のGoogle Workspace内で使用。 */
const SB_BOOK_='SCHOOL_BROADCAST_BOOK';
const SB_OWNER_='SCHOOL_BROADCAST_OWNER';
const SB_TZ_='Asia/Tokyo';
const SB_RECORDS_='放送情報';
const SB_MEMBERS_='利用者';
const SB_SCRIPTS_='放送原稿';
const SB_CATEGORIES_=['生徒会','給食','保体','生活','整美','文化','学習','その他'];
const SB_MAX_CARDS_=24;
const SB_HEADERS_={
  '放送情報':['日付','給食','献立','ボール貸し出し','その他の連絡','更新日時','版'],
  '利用者':['学校メールアドレス','役割'],
  '放送原稿':['放送日','原稿データ','更新日時','版']
};
const SB_ROLE_={'生徒会':{write:true,read:false},'原稿入力':{write:true,read:false},'放送部':{write:false,read:true},'両方':{write:true,read:true}};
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
      }else if(name===SB_SCRIPTS_){
        tab.setColumnWidth(2,420);tab.getRange('A:A').setNumberFormat('@');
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
// 旧「放送情報」は読み取り専用。新形式で最初に保存する際だけ、その日の旧データを引き継ぐ。
function sbLegacyCards_(record){
  const cards=[];
  const add=(id,category,text)=>cards.push({id,category,text});
  const menu=record.menu.split(/\n+/).map(x=>x.trim()).filter(Boolean).join('、');
  if(record.lunch==='none')add('legacy-lunch','給食','今日は給食はありません。');
  if(record.lunch==='menu'&&menu)add('legacy-lunch','給食','今日の給食は、'+menu+'です。');
  if(['yes','no'].includes(record.balls))add('legacy-balls','保体',sbBalls_(record.balls));
  if(record.notice.trim())add('legacy-notice','その他',record.notice.trim());
  return cards;
}
function sbBalls_(value){return value==='yes'?'本日の昼休みは、ボールの貸し出しを行います。':'本日の昼休みのボールの貸し出しはありません。';}
function sbReadDay_(book,date){
  const tab=book.getSheetByName(SB_SCRIPTS_);
  let index=0,range=null,previous=null;
  if(tab){
    sbCheckHeader_(tab,SB_SCRIPTS_);
    if(tab.getLastRow()-1>SB_MAX_RECORDS_)throw Error('原稿件数が上限を超えています。');
    index=sbFind_(tab,date);
    if(index){
      range=tab.getRange(index,1,1,4);previous=range.getValues()[0];
      const cards=JSON.parse(previous[1]);
      if(!Array.isArray(cards)||cards.length>SB_MAX_CARDS_||cards.some(c=>!c||typeof c.id!=='string'||!SB_CATEGORIES_.includes(c.category)||typeof c.text!=='string')||
         new Set(cards.map(c=>c.id)).size!==cards.length||!previous[3])throw Error('原稿データを確認してください。');
      const updated=previous[2] instanceof Date?Utilities.formatDate(previous[2],SB_TZ_,'yyyy-MM-dd HH:mm'):String(previous[2]??'');
      return {cards,updated,version:String(previous[3]),tab,range,previous};
    }
  }
  const legacy=book.getSheetByName(SB_RECORDS_);
  if(legacy){
    const source=sbRecords_(book), row=sbFind_(source,date);
    if(row){
      const old=sbRecord_(source.getRange(row,1,1,7).getValues()[0],date);
      return {cards:sbLegacyCards_(old),updated:old.updated,version:'legacy:'+old.version,tab,range,previous};
    }
  }
  return {cards:[],updated:'',version:'',tab,range,previous};
}
function sbCardsReply_(access,date,state){
  return {ok:true,today:sbToday_(),date,role:access.label,canWrite:access.write,canRead:access.read,
    script:access.read?{cards:state.cards.map(({id,category,text})=>({id,category,text})),version:state.version,updated:state.updated}:null};
}
function getSchoolBroadcast(date){
  try{
    const access=sbAccess_();if(access.error)return {ok:false,denied:true,error:access.error};
    const wanted=date||sbToday_();
    if(!sbDay_(wanted))return {ok:false,error:'日付を確認してください。'};
    return sbCardsReply_(access,wanted,access.read?sbReadDay_(access.book,wanted):null);
  }catch(error){return {ok:false,error:'原稿を取得できませんでした。再読み込みしても続く場合は、先生に連絡してください。'};}
}
function sbText_(x,max){
  if(typeof x!=='string'||x.length>max+20||/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/.test(x))return null;
  const text=x.replace(/\r\n?/g,'\n').trim();
  return text.length<=max?text:null;
}
function sbCompose_(change){
  const text=sbText_(change.text,1000);
  if(text===null||!SB_CATEGORIES_.includes(change.category))return null;
  if(change.category==='保体'){
    if(!['yes','no'].includes(change.balls))return null;
    return [sbBalls_(change.balls),text].filter(Boolean).join('\n\n');
  }
  if(change.category==='給食'){
    if(!Number.isInteger(change.milk)||change.milk<0||change.milk>9999)return null;
    const sentence=change.milk===0?'昨日の牛乳の残りはありませんでした。':'昨日の牛乳は、'+change.milk+'本残りました。';
    return [sentence,text].filter(Boolean).join('\n\n');
  }
  return text||null;
}
function sbSaveDay_(book,date,state,cards){
  const json=JSON.stringify(cards);
  if(json.length>47000)return {ok:false,error:'原稿全体が長すぎるため保存できません。文章を短くしてください。'};
  const tab=state.tab||book.insertSheet(SB_SCRIPTS_);
  if(!tab.getLastRow()){
    const header=SB_HEADERS_[SB_SCRIPTS_];
    tab.getRange(1,1,1,header.length).setValues([header]).setFontWeight('bold').setBackground('#dceaf4');
    tab.setFrozenRows(1);tab.setColumnWidth(2,420);tab.getRange('A:A').setNumberFormat('@');
  }
  if(!state.range&&tab.getLastRow()-1>=SB_MAX_RECORDS_)return {ok:false,error:'登録日数が上限に達しました。先生に連絡してください。'};
  if(state.range&&state.range.getFormulas()[0].some(Boolean))return {ok:false,error:'管理用シートの数式は上書きできません。先生に連絡してください。'};
  const dest=tab.getLastRow()+1;
  if(!state.range&&dest>tab.getMaxRows())tab.insertRowsAfter(tab.getMaxRows(),1);
  const range=state.range||tab.getRange(dest,1,1,4), dateTime=new Date(), version=Utilities.getUuid();
  try{range.setValues([[date,json,dateTime,version]]);SpreadsheetApp.flush();}
  catch(error){
    try{if(state.previous)range.setValues([state.previous]);else range.clearContent();SpreadsheetApp.flush();}
    catch(rollback){return {ok:false,stale:true,error:'保存状態を確認できません。最新の内容を確認してください。'};}
    return {ok:false,error:'保存できませんでした。入力内容を残して、再試行してください。'};
  }
  return {ok:true,cards,updated:Utilities.formatDate(dateTime,SB_TZ_,'yyyy-MM-dd HH:mm'),version};
}
function sbMutate_(change,permission,apply){
  const lock=LockService.getScriptLock();let locked=false;
  try{
    lock.waitLock(15000);locked=true;
    const access=sbAccess_();
    if(access.error||!access[permission])return {ok:false,denied:true,error:'この操作を行う権限がありません。'};
    if(!change||!sbDay_(change.date))return {ok:false,error:'放送日を確認してください。'};
    const state=sbReadDay_(access.book,change.date);
    const changes=apply(state);
    if(!changes.ok)return changes;
    if(changes.noop)return sbCardsReply_(access,change.date,state);
    const saved=sbSaveDay_(access.book,change.date,state,changes.cards);
    return saved.ok?sbCardsReply_(access,change.date,saved):saved;
  }catch(error){return {ok:false,error:'保存できませんでした。時間をおいて再試行してください。'};}
  finally{if(locked)lock.releaseLock();}
}
function saveBroadcastSubmission(change){
  return sbMutate_(change,'write',state=>{
    const key=change.requestId;
    if(typeof key!=='string'||!/^[a-z0-9-]{16,64}$/i.test(key))return {ok:false,error:'入力画面を開き直してから送信してください。'};
    const id='card-'+key;
    if(state.cards.some(c=>c.id===id))return {ok:true,noop:true};
    const text=sbCompose_(change);
    if(text===null)return {ok:false,error:'委員会・定型項目・原稿を確認してください。'};
    if(state.cards.length>=SB_MAX_CARDS_)return {ok:false,error:'この日の原稿は24件までです。先生に確認してください。'};
    return {ok:true,cards:[...state.cards,{id,category:change.category,text}]};
  });
}
function saveBroadcastScript(change){
  return sbMutate_(change,'read',state=>{
    if(typeof change.version!=='string'||change.version!==state.version)
      return {ok:false,stale:true,error:'別の原稿が届いたか編集されました。下書きを控え、最新を確認してから保存してください。'};
    if(!Array.isArray(change.cards)||change.cards.length!==state.cards.length)
      return {ok:false,error:'原稿が一致しません。最新の内容を確認してください。'};
    const known=new Map(state.cards.map(c=>[c.id,c])), cards=[];
    for(const edit of change.cards){
      const c=edit&&known.get(edit.id), text=edit&&sbText_(edit.text,1500);
      if(!c||!text)return {ok:false,error:'原稿が空欄か、内容を確認できません。'};
      known.delete(c.id);cards.push({...c,text});
    }
    if(cards.every((c,i)=>c.id===state.cards[i].id&&c.text===state.cards[i].text))
      return {ok:true,noop:true};
    return {ok:true,cards};
  });
}
