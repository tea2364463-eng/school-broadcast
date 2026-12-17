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
const day='2026-12-17', base={date:day,version:'',lunch:'menu',menu:'麦ごはん\nカレー\n牛乳',balls:'yes',notice:''};
test('setup is repeatable and time-zone based; dates validated',()=>{
  const {g,tabs,stats}=harness();
  assert.equal(g.getSchoolBroadcast(day).ok,false);g.setupSchoolBroadcast();assert.equal(tabs.size,2);
  const n=stats.write;g.setupSchoolBroadcast();assert.equal(stats.write,n);
  assert.match(g.getSchoolBroadcast().today,/^\d{4}-\d\d-\d\d$/);
  assert.equal(g.sbDateKey_(new Date('2026-12-16T15:00:00Z')),day);
  assert.equal(g.getSchoolBroadcast('2026-02-30').ok,false);
});
test('council writes, club reads, unknown and unidentified cannot access',()=>{
  const {g,tabs,user,stats}=harness();g.setupSchoolBroadcast();
  tabs.get('利用者').getRange(2,1,2,2).setValues([['student@school.invalid','生徒会'],['club@school.invalid','放送部']]);
  user.active='STUDENT@school.invalid';assert.equal(g.getSchoolBroadcast(day).script,null);
  assert.equal(g.saveSchoolBroadcast(base).ok,true);
  user.active='club@school.invalid';const d=g.getSchoolBroadcast(day);assert.equal(d.record,null);assert.equal(d.canWrite,false);
  assert.match(d.script.lines[1],/麦ごはん、カレー、牛乳/);
  const n=stats.write;assert.equal(g.saveSchoolBroadcast(base).ok,false);
  for(const email of ['','unknown@school.invalid']){user.active=email;assert.equal(g.getSchoolBroadcast(day).denied,true);assert.equal(g.saveSchoolBroadcast(base).ok,false);}
  assert.equal(stats.write,n);
});
test('missing fields are not treated as no; unrelated announcements still available',()=>{
  const {g}=harness();g.setupSchoolBroadcast();
  const partial=g.saveSchoolBroadcast({...base,lunch:'',menu:'',balls:'',notice:'今日はリハーサルを行います。'});
  assert.equal(partial.script.ready,false);assert.equal(partial.script.lines.length,0);assert.equal(partial.script.missing.length,2);
  assert.equal(partial.script.noticeLines[0],'今日はリハーサルを行います。');
  const ready=g.saveSchoolBroadcast({...base,version:partial.record.version,lunch:'none',balls:'no'});
  assert.equal(ready.script.ready,true);assert.equal(ready.record.menu,'');
  assert.match(ready.script.lines.join('\n'),/給食はありません。[\s\S]*貸し出しはありません。/);
});
test('updates same date, rejects stale writes and formulas, keeps dates independent',()=>{
  const {g,tabs}=harness();g.setupSchoolBroadcast();
  const saved=g.saveSchoolBroadcast(base);assert.equal(saved.ok,true);
  assert.equal(g.saveSchoolBroadcast({...base,balls:'no'}).stale,true);
  assert.equal(g.saveSchoolBroadcast({...base,version:saved.record.version,notice:' =SUM(1,2)'}).ok,false);
  const next=g.saveSchoolBroadcast({...base,version:saved.record.version,balls:'no'});assert.equal(next.ok,true);
  assert.equal(g.getSchoolBroadcast(day).record.balls,'no');
  assert.equal(g.getSchoolBroadcast('2026-12-18').script.ready,false);
  assert.equal(tabs.get('放送情報').getLastRow(),2);
});
module.exports={harness};
