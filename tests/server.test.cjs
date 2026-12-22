const test=require('node:test'), assert=require('node:assert/strict'), vm=require('node:vm'), fs=require('node:fs'), path=require('node:path');
const code=fs.readFileSync(path.join(__dirname,'..','Code.gs'),'utf8');
function harness(){
  const tabs=new Map(),props=new Map(),user={active:'owner@school.invalid',owner:'owner@school.invalid'},stats={write:0};let uuid=0;
  function tab(name){
    const rows=[];
    const t={rows,getLastRow(){for(let i=rows.length-1;i>=0;i--)if(rows[i]?.some(x=>x!==''&&x!=null))return i+1;return 0;},getMaxRows:()=>1000,insertRowsAfter(){},setFrozenRows(){},setColumnWidth(){},
      getRange(row,col,n=1,w=1){
        const r={
          setNumberFormat(){return r;},setFontWeight(){return r;},setBackground(){return r;},
          setValues(values){stats.write++;values.forEach((v,i)=>{const current=rows[row+i-1]||[];v.forEach((x,j)=>current[col+j-1]=x);rows[row+i-1]=current;});return r;},
          getValues(){return Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>rows[row+i-1]?.[col+j-1]??''));},
          getFormulas(){return r.getValues().map(v=>v.map(x=>String(x).startsWith('=')?x:''));},
          clearContent(){return r.setValues(Array.from({length:n},()=>Array(w).fill('')));}
        };return r;
      }
    };tabs.set(name,t);return t;
  }
  const book={getId:()=>'test-sheet',insertSheet:tab,getSheetByName:name=>tabs.get(name)||null};
  const format=(date,tz,style)=>{
    assert.equal(tz,'Asia/Tokyo');
    const jst=new Date(date.getTime()+9*3600000).toISOString();
    return style==='yyyy-MM-dd'?jst.slice(0,10):jst.slice(0,16).replace('T',' ');
  };
  const g=vm.createContext({
    Date,SpreadsheetApp:{getActiveSpreadsheet:()=>book,openById:id=>{assert.equal(id,'test-sheet');return book;},flush(){}},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperties:o=>Object.entries(o).forEach(([k,v])=>props.set(k,v))})},
    LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})}, Utilities:{formatDate:format,getUuid:()=>String(++uuid)},
    Session:{getActiveUser:()=>({getEmail:()=>user.active}),getEffectiveUser:()=>({getEmail:()=>user.owner})}
  });vm.runInContext(code,g);return {g,tabs,user,stats};
}
const day='2026-12-17', input=(n,category,text='',opts={})=>({date:day,requestId:'000000000000000'+n,category,text,balls:'',milk:null,...opts});
test('setup creates all three tabs, is repeatable and validates dates',()=>{
  const {g,tabs,stats}=harness();assert.equal(g.getSchoolBroadcast(day).ok,false);
  g.setupSchoolBroadcast();assert.equal(tabs.size,3);const n=stats.write;g.setupSchoolBroadcast();assert.equal(stats.write,n);
  assert.equal(g.sbDateKey_(new Date('2026-12-16T15:00:00Z')),day);
  assert.equal(g.getSchoolBroadcast('2026-02-30').ok,false);
});
test('eight categories, template zero and yes/no, independent cards, idempotent submission',()=>{
  const {g,tabs}=harness();g.setupSchoolBroadcast();
  const a=input(1,'給食','食器はそろえてください。',{milk:0});
  assert.equal(g.saveBroadcastSubmission(a).ok,true);
  assert.equal(g.saveBroadcastSubmission(a).script.cards.length,1);
  assert.equal(g.saveBroadcastSubmission(input(2,'保体','',{balls:'no'})).ok,true);
  assert.equal(g.saveBroadcastSubmission(input(3,'保体','',{balls:'yes'})).ok,true);
  let n=4;for(const c of ['生徒会','生活','整美','文化','学習','その他'])assert.ok(g.saveBroadcastSubmission(input(n++,c,c+'からのお知らせ')).ok);
  const cards=g.getSchoolBroadcast(day).script.cards;
  assert.equal(cards.length,9);assert.match(cards[0].text,/残りはありませんでした。\n\n食器は/);
  assert.match(cards[1].text,/貸し出しはありません。/);assert.match(cards[2].text,/貸し出しを行います。/);
  assert.equal(tabs.get('放送原稿').getLastRow(),2);
  assert.equal(g.getSchoolBroadcast('2026-12-18').script.cards.length,0);
  for(const opts of [{milk:null},{milk:-1},{milk:1.5},{milk:'0'}])assert.equal(g.saveBroadcastSubmission(input(20,'給食','',opts)).ok,false);
  assert.equal(g.saveBroadcastSubmission(input(21,'保体')).ok,false);
  assert.equal(g.saveBroadcastSubmission(input(22,'文化')).ok,false);
  assert.equal(g.saveBroadcastSubmission(input(23,'不明','本文')).ok,false);
});
test('submitter cannot read; broadcasting club edits and reorders but cannot submit; unknown cannot access',()=>{
  const {g,tabs,user,stats}=harness();g.setupSchoolBroadcast();
  tabs.get('利用者').getRange(2,1,3,2).setValues([['student@school.invalid','生徒会'],['club@school.invalid','放送部'],['writer@school.invalid','原稿入力']]);
  user.active='STUDENT@school.invalid';
  const a=g.saveBroadcastSubmission(input(1,'生徒会','明日も活動します。')); assert.equal(a.ok,true);assert.equal(a.script,null);
  assert.equal(g.getSchoolBroadcast(day).script,null);
  assert.equal(g.saveBroadcastScript({date:day,version:'',cards:[]}).denied,true);
  user.active='writer@school.invalid';assert.ok(g.saveBroadcastSubmission(input(2,'学習','図書室に集合。')).ok);
  user.active='club@school.invalid';const orig=g.getSchoolBroadcast(day).script;
  assert.equal(g.saveBroadcastSubmission(input(3,'生活','本文')).denied,true);
  const cards=[orig.cards[1],{...orig.cards[0],text:'明日の放課後に活動します。'}];
  assert.equal(g.saveBroadcastScript({date:day,version:orig.version,cards:[cards[0],cards[0]]}).ok,false);
  assert.equal(g.saveBroadcastScript({date:day,version:orig.version,cards:[cards[0]]}).ok,false);
  const saved=g.saveBroadcastScript({date:day,version:orig.version,cards});
  assert.ok(saved.ok);assert.equal(saved.script.cards[0].category,'学習');assert.equal(saved.script.cards[1].text,cards[1].text);
  assert.equal(g.saveBroadcastScript({date:day,version:orig.version,cards}).stale,true);
  const written=stats.write;
  for(const email of ['', 'unknown@school.invalid']){user.active=email;
    assert.equal(g.getSchoolBroadcast(day).denied,true);assert.equal(g.saveBroadcastSubmission(input(3,'文化','本文')).denied,true);
    assert.equal(g.saveBroadcastScript({date:day,version:'',cards:[]}).denied,true);
  }
  assert.equal(stats.write,written);
});
test('legacy cards migrate lazily without changing old rows; stale edit does not drop new card',()=>{
  const {g,tabs}=harness();g.setupSchoolBroadcast();
  const old=[day,'menu','ごはん\n牛乳','no','連絡',new Date('2026-12-17T01:00:00Z'),'old'];
  tabs.get('放送情報').getRange(2,1,1,7).setValues([old]);
  const legacy=g.getSchoolBroadcast(day).script;
  assert.equal(legacy.cards.map(c=>c.category).join(','),'給食,保体,その他');
  assert.equal(tabs.get('放送原稿').getLastRow(),1);
  const x=g.saveBroadcastSubmission(input(4,'文化','=記号から始まる本文'));
  assert.ok(x.ok);assert.equal(x.script.cards.length,4);assert.equal(x.script.cards.at(-1).text,'=記号から始まる本文');
  assert.equal(g.saveBroadcastScript({date:day,version:legacy.version,cards:legacy.cards}).stale,true);
  assert.deepEqual(tabs.get('放送情報').rows[1],old);
  const raw=tabs.get('放送原稿').rows[1][1];assert.equal(raw[0],'[');assert.equal(JSON.parse(raw).length,4);
});
