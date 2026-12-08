import {readFileSync} from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';
import {test} from 'node:test';

const source = readFileSync(new URL('./Code.gs', import.meta.url), 'utf8');
function harness() {
  let email = 'member@is-tech.co.jp', effective = 'ken.kinoshita@is-tech.co.jp', unlocked = 0;
  const data = [['ID','エンジニア名','顔合わせ日時（日本時間）','面接ステータス','顔合わせ後メモ','その他メモ','対応Slack','バージョン','作成日時','作成者','更新日時','更新者','Google Meet URL']];
  const permissions = [{type:'user',role:'owner',emailAddress:effective},{type:'domain',role:'reader',domain:'is-tech.co.jp',allowFileDiscovery:false}];
  const writes = [];
  const sheet = {getLastRow:()=>data.length,getRange:(r,c,n,w)=>({getValues:()=>data.slice(r-1,r-1+n).map(row=>Array.from({length:w},(_,i)=>row[c-1+i] ?? '')),setValues:values=>{values.forEach((row,i)=>row.forEach((v,j)=>{data[r-1+i][c-1+j]=v;}));}})};
  const sandbox = {
    console, Date, Session:{getActiveUser:()=>({getEmail:()=>email}),getEffectiveUser:()=>({getEmail:()=>effective})},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='SPREADSHEET_ID'?'test-sheet':k==='SETUP_READY'?'true':null})},
    Drive:{Permissions:{list:()=>({permissions})}},
    DriveApp:{getFileById:()=>({getUrl:()=>'https://example.invalid/sheet',isShareableByEditors:()=>false})},
    SpreadsheetApp:{flush:()=>{},openById:()=>({getSheetByName:()=>sheet})},
    LockService:{getScriptLock:()=>({waitLock:()=>{},releaseLock:()=>unlocked++})},
    Utilities:{getUuid:()=>'10000000-0000-4000-8000-000000000001',formatDate:d=>new Date(d.getTime()+9*3600000).toISOString().slice(0,16)},
    Sheets:{Spreadsheets:{Values:{append:(body,id,range,options)=>{writes.push({body,options});data.push(body.values[0]);},update:(body,id,range,options)=>{writes.push({body,options});const row=Number(range.match(/!A(\d+)/)[1]);data[row-1]=body.values[0];}}}}
  };
  vm.createContext(sandbox); vm.runInContext(source,sandbox);
  return {api:sandbox,sheet,data,permissions,writes,email:value=>email=value,effective:value=>effective=value,unlocked:()=>unlocked};
}
const input = {name:'テスト太郎',scheduledAt:'2026-12-10T14:30',status:'予定確定',afterMemo:'',otherMemo:'',slackUrl:'https://example.slack.com/archives/C123/p456'};

test('組織外・未認証・ドメイン偽装をすべて拒否する',()=>{
  const h=harness();
  for(const email of ['', 'user@gmail.com','user@is-tech.co.jp.evil.test','user@evil-is-tech.co.jp','user@@is-tech.co.jp']){
    h.email(email); assert.throws(()=>h.api.getAppData(),/ACCESS_DENIED/);assert.throws(()=>h.api.saveInterview(input),/ACCESS_DENIED/);
  }
  assert.equal(h.writes.length,0);
});
test('別の所有者から実行・初期設定の横取りを拒否する',()=>{
  const h=harness();assert.throws(()=>h.api.setupApplication(),/所有者/);
  h.effective('other@is-tech.co.jp');assert.throws(()=>h.api.getAppData(),/OWNER_MISMATCH/);
});
test('登録後に全項目を取得でき、更新者は入力ではなく認証から決まる',()=>{
  const h=harness();const saved=h.api.saveInterview({...input,updatedBy:'spoof@is-tech.co.jp'});
  assert.equal(saved.version,1);assert.equal(saved.updatedBy,'member@is-tech.co.jp');assert.equal(saved.createdBy,'member@is-tech.co.jp');
  assert.equal(h.api.getAppData().interviews[0].name,input.name);assert.equal(h.unlocked(),1);
});
test('同時更新を検出し、古い内容で上書きしない',()=>{
  const h=harness(),first=h.api.saveInterview(input);
  h.email('second@is-tech.co.jp');const second=h.api.saveInterview({...input,id:first.id,version:1,afterMemo:'面談後メモ'});
  assert.equal(second.version,2);assert.equal(second.createdBy,first.createdBy);assert.equal(second.updatedBy,'second@is-tech.co.jp');
  assert.throws(()=>h.api.saveInterview({...input,id:first.id,version:1,afterMemo:'古い内容'}),/CONFLICT/);
  assert.equal(h.api.getAppData().interviews[0].afterMemo,'面談後メモ');assert.equal(h.writes.length,2);assert.equal(h.unlocked(),3);
});
test('共有権限が外部に広がった場合は取得・保存を拒否する',()=>{
  for(const permission of [{type:'anyone',role:'reader'},{type:'user',role:'reader',emailAddress:'outside@gmail.com'},{type:'group',role:'reader',emailAddress:'group@is-tech.co.jp'},{type:'domain',role:'writer',domain:'is-tech.co.jp'}]){
    const h=harness();h.permissions.push(permission);assert.throws(()=>h.api.getAppData(),/共有範囲/);assert.throws(()=>h.api.saveInterview(input),/共有範囲/);assert.equal(h.writes.length,0);
  }
});
test('不正な日時・ステータス・Slack URLを拒否する',()=>{
  const h=harness();
  for(const change of [{name:''},{status:'不明'},{scheduledAt:'2026-02-30T10:00'},{scheduledAt:'2026-13-01T10:00'},{scheduledAt:''},{slackUrl:'javascript:alert(1)'},{slackUrl:'https://slack.com.evil.test/archives/C123'},{slackUrl:'https://user@slack.com/archives/C123'},{slackUrl:'https://example.slack.com:443/archives/C123'}])assert.throws(()=>h.api.saveInterview({...input,...change}));
  assert.equal(h.writes.length,0);
});
test('日程未定を登録でき、数式に見えるメモはRAWで保存する',()=>{
  const h=harness();const saved=h.api.saveInterview({...input,scheduledAt:'',status:'日程調整中',afterMemo:'=IMPORTXML("https://evil.invalid","//body")'});
  assert.equal(saved.scheduledAt,'');assert.match(saved.afterMemo,/^=IMPORTXML/);assert.equal(h.writes[0].options.valueInputOption,'RAW');assert.equal(h.writes[0].options.insertDataOption,'OVERWRITE');
});
test('存在しない記録・不正バージョンを更新しない',()=>{
  const h=harness();assert.throws(()=>h.api.saveInterview({...input,id:'20000000-0000-4000-8000-000000000002',version:1}),/見つかりません/);
  assert.throws(()=>h.api.saveInterview({...input,id:'20000000-0000-4000-8000-000000000002',version:'1'}),/バージョン/);assert.equal(h.writes.length,0);
});
test('列の入れ替え・削除後は誤った列に書き込まない',()=>{
  const h=harness();h.data[0][1]='変更された列';assert.throws(()=>h.api.saveInterview(input),/列構成/);assert.equal(h.writes.length,0);
});

const html=readFileSync(new URL('./Index.html',import.meta.url),'utf8');
test('HTML内のスクリプトに構文エラーがない',()=>{new vm.Script(html.match(/<script>([\s\S]*)<\/script>/)[1]);});
test('公開設定が組織内限定・指定所有者の実行になっている',()=>{
  const manifest=JSON.parse(readFileSync(new URL('./appsscript.json',import.meta.url),'utf8'));
  assert.deepEqual(manifest.webapp,{executeAs:'USER_DEPLOYING',access:'DOMAIN'});
});

test('Google Meet URLを登録・更新・削除でき、既存メモを維持する',()=>{
  const h=harness();
  const saved=h.api.saveInterview({...input,meetUrl:'https://meet.google.com/abc-defg-hij?authuser=0',afterMemo:'既存メモ'});
  assert.equal(h.api.getAppData().interviews[0].meetUrl,saved.meetUrl);
  const updated=h.api.saveInterview({...saved,meetUrl:'https://meet.google.com/xyz-abcd-efg'});
  assert.equal(updated.meetUrl,'https://meet.google.com/xyz-abcd-efg');
  assert.equal(updated.afterMemo,'既存メモ');
  assert.equal(h.api.saveInterview({...updated,meetUrl:''}).meetUrl,'');
});
test('Google Meet以外のURL・偽装URL・不正な値を拒否する',()=>{
  const h=harness();
  for(const meetUrl of ['http://meet.google.com/abc-defg-hij','https://meet.google.com.evil.test/abc-defg-hij','https://user@meet.google.com/abc-defg-hij','https://meet.google.com:443/abc-defg-hij','javascript:alert(1)','https://meet.google.com/', 'https://meet.google.com/abc-defg-hij?q=<script>', 123]) {
    assert.throws(()=>h.api.saveInterview({...input,meetUrl}));
  }
  assert.equal(h.writes.length,0);
});
test('旧12列のデータを保持してMeet列を一度だけ追加する',()=>{
  const h=harness();const saved=h.api.saveInterview(input);
  h.data[0].pop();h.data[1].pop();
  assert.equal(h.api.getAppData().interviews[0].meetUrl,'');
  assert.equal(h.data[0][12],'Google Meet URL');
  assert.equal(h.api.getAppData().interviews[0].id,saved.id);
  const updated=h.api.saveInterview({...saved,meetUrl:'https://meet.google.com/abc-defg-hij'});
  assert.equal(updated.version,2);assert.equal(h.data[0].length,13);
});
test('Meet追加先に別の見出しがある場合は上書きしない',()=>{
  const h=harness();h.data[0][12]='既存の別項目';
  assert.throws(()=>h.api.getAppData(),/列構成/);
  assert.equal(h.data[0][12],'既存の別項目');
});

test('改善投稿は認証と入力を検証しRAW保存して一覧取得できる',()=>{
  const h=harness();h.api.requestSheet_=()=>({id:'test-sheet',sheet:h.sheet});
  assert.throws(()=>h.api.postFeatureRequest(''),/改善内容/);
  assert.throws(()=>h.api.postFeatureRequest('x'.repeat(10001)),/改善内容/);
  h.api.postFeatureRequest('=改善要望');
  assert.equal(h.writes[0].options.valueInputOption,'RAW');
  assert.equal(h.api.listFeatureRequests()[0].text,'=改善要望');
  h.email('outside@example.com');
  assert.throws(()=>h.api.listFeatureRequests(),/ACCESS_DENIED/);
  assert.throws(()=>h.api.postFeatureRequest('要望'),/ACCESS_DENIED/);
});
