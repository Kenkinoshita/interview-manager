/** エンジニア顔合わせ管理 / Google Workspace 専用 */
const CONFIG = Object.freeze({
  owner: 'ken.kinoshita@is-tech.co.jp', domain: 'is-tech.co.jp',
  title: 'エンジニア顔合わせ管理', sheet: '顔合わせ',
  statuses: ['日程調整中', '予定確定', '実施済み', '結果待ち', '決定', '見送り', '辞退'],
  headers: ['ID', 'エンジニア名', '顔合わせ日時（日本時間）', '面接ステータス', '顔合わせ後メモ', 'その他メモ', '対応Slack', 'バージョン', '作成日時', '作成者', '更新日時', '更新者', 'Google Meet URL']
});

function requireUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email || email.split('@').length !== 2 || email.split('@')[1] !== CONFIG.domain) {
    throw new Error('ACCESS_DENIED: is-tech.co.jp の組織アカウントでログインしてください。');
  }
  // 実行ユーザーも固定。別アカウントでコピー・公開した場合は動作させない。
  if (String(Session.getEffectiveUser().getEmail()).toLowerCase() !== CONFIG.owner) {
    throw new Error('OWNER_MISMATCH: 指定の組織アカウントから公開してください。');
  }
  return email;
}

/** エディタで所有者が初回実行。ブラウザから他ユーザーが呼んでも拒否する。 */
function setupApplication() {
  const email = requireUser_();
  if (email !== CONFIG.owner) throw new Error('所有者のみ初期設定できます。');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    let id = props.getProperty('SPREADSHEET_ID');
    if (!id) {
      const ss = SpreadsheetApp.create(CONFIG.title);
      id = ss.getId();
      // 途中失敗時にも同じシートで再開できるよう、作成直後に記録する。
      props.setProperty('SPREADSHEET_ID', id);
      ss.setSpreadsheetTimeZone('Asia/Tokyo');
      const sheet = ss.getSheets()[0].setName(CONFIG.sheet);
      sheet.getRange(1, 1, 1, CONFIG.headers.length).setValues([CONFIG.headers]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, CONFIG.headers.length).setBackground('#16352e').setFontColor('#ffffff').setFontWeight('bold');
      sheet.setColumnWidths(1, CONFIG.headers.length, 180);
      sheet.setColumnWidths(5, 2, 360);
      sheet.getRange(1, 1, sheet.getMaxRows(), CONFIG.headers.length).setVerticalAlignment('top').setWrap(true);
      sheet.getRange(1, 1, sheet.getMaxRows(), CONFIG.headers.length).createFilter();
      SpreadsheetApp.flush();
    }
    const file = DriveApp.getFileById(id);
    // 新規ファイル専用。グループ・個別の追加共有があれば自動変更せず停止。
    const permissions = permissionList_(id);
    if (permissions.some(p => p.role !== 'owner' && !(p.type === 'domain' && p.domain === CONFIG.domain))) {
      throw new Error('保存先に想定外の共有権限があります。共有設定を確認してください。');
    }
    file.setShareableByEditors(false);
    // 一般利用者はシートを閲覧し、登録・更新はアプリ経由で行う。
    file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    assertSheetSecurity_(id);
    props.setProperty('SETUP_READY', 'true');
    const result = {spreadsheetUrl: file.getUrl(), domain: CONFIG.domain, spreadsheetAccess: '組織内・リンクを知っている人が閲覧可能'};
    console.log(JSON.stringify(result));
    return result;
  } finally { lock.releaseLock(); }
}

function permissionList_(id) {
  let pageToken;
  const permissions = [];
  do {
    const page = Drive.Permissions.list(id, {fields: 'nextPageToken,permissions(id,type,role,domain,emailAddress,allowFileDiscovery)', pageSize: 100, pageToken: pageToken});
    permissions.push.apply(permissions, page.permissions || []);
    pageToken = page.nextPageToken;
  } while (pageToken);
  return permissions;
}

function assertSheetSecurity_(id) {
  const permissions = permissionList_(id);
  const owner = permissions.find(p => p.role === 'owner');
  if (!owner || owner.emailAddress.toLowerCase() !== CONFIG.owner || permissions.some(p =>
    p.role !== 'owner' && !(p.type === 'domain' && p.domain === CONFIG.domain && p.role === 'reader' && !p.allowFileDiscovery)
  )) throw new Error('保存先の共有範囲が組織内閲覧限定ではありません。所有者に確認してください。');
  if (!permissions.some(p => p.type === 'domain' && p.domain === CONFIG.domain && p.role === 'reader')) {
    throw new Error('保存先の組織内共有が設定されていません。');
  }
  if (DriveApp.getFileById(id).isShareableByEditors()) throw new Error('保存先の再共有を無効にしてください。');
}

function storage_(lockHeld) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  if (!id || props.getProperty('SETUP_READY') !== 'true') throw new Error('初期設定が完了していません。');
  assertSheetSecurity_(id);
  const sheet = SpreadsheetApp.openById(id).getSheetByName(CONFIG.sheet);
  if (!sheet) throw new Error('保存先のシートが見つかりません。');
  function checkHeaders() {
    const headers = sheet.getRange(1, 1, 1, CONFIG.headers.length).getValues()[0];
    if (JSON.stringify(headers) === JSON.stringify(CONFIG.headers)) return;
    if (JSON.stringify(headers.slice(0, 12)) !== JSON.stringify(CONFIG.headers.slice(0, 12)) || headers[12]) {
      throw new Error('保存先の列構成が変更されています。');
    }
    // 既存12列は移動せず、末尾にMeet列を追加する。
    sheet.getRange(1, 13, 1, 1).setValues([['Google Meet URL']]);
    SpreadsheetApp.flush();
  }
  const headers = sheet.getRange(1, 1, 1, CONFIG.headers.length).getValues()[0];
  if (JSON.stringify(headers) !== JSON.stringify(CONFIG.headers)) {
    const lock = lockHeld ? null : LockService.getScriptLock();
    if (lock) lock.waitLock(30000);
    try { checkHeaders(); } finally { if (lock) lock.releaseLock(); }
  }
  return {id: id, sheet: sheet};
}

function doGet() {
  try {
    requireUser_();
    return HtmlService.createHtmlOutputFromFile('Index').setTitle(CONFIG.title)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (_) {
    return HtmlService.createHtmlOutput('<!doctype html><html lang="ja"><meta charset="utf-8"><title>アクセスできません</title><body style="font:16px sans-serif;padding:48px"><h1>アクセスできません</h1><p>is-tech.co.jp の組織アカウントでログインしてください。解決しない場合はアプリの所有者に確認してください。</p></body></html>');
  }
}

function getAppData() {
  const email = requireUser_();
  const store = storage_();
  return {email: email, domain: CONFIG.domain, statuses: CONFIG.statuses,
    spreadsheetUrl: DriveApp.getFileById(store.id).getUrl(),
    interviews: rows_(store.sheet).map(item => fromRow_(item.values))};
}

function rows_(sheet) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return [];
  return sheet.getRange(2, 1, count, CONFIG.headers.length).getValues()
    .map((values, index) => ({values: values, row: index + 2})).filter(item => item.values[0]);
}

function fromRow_(r) {
  return {id: String(r[0]), name: String(r[1]), scheduledAt: String(r[2]), status: String(r[3]),
    afterMemo: String(r[4]), otherMemo: String(r[5]), slackUrl: String(r[6]), version: Number(r[7]),
    createdAt: String(r[8]), createdBy: String(r[9]), updatedAt: String(r[10]), updatedBy: String(r[11]), meetUrl: String(r[12] || '')};
}

function validate_(input) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new Error('入力内容を確認してください。');
  function field(name, max) {
    if (input[name] == null) return '';
    if (typeof input[name] !== 'string') throw new Error('入力形式が正しくありません。');
    const value = input[name].trim();
    if (value.length > max || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value)) throw new Error('入力文字数または文字を確認してください。');
    return value;
  }
  const item = {id: field('id', 80), name: field('name', 120), scheduledAt: field('scheduledAt', 16),
    status: field('status', 30), afterMemo: field('afterMemo', 10000), otherMemo: field('otherMemo', 10000), slackUrl: field('slackUrl', 2000), meetUrl: field('meetUrl', 2000)};
  if (!item.name) throw new Error('エンジニア名を入力してください。');
  if (!CONFIG.statuses.includes(item.status)) throw new Error('面接ステータスを選択してください。');
  if (item.scheduledAt) {
    if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(item.scheduledAt)) throw new Error('日時の形式が正しくありません。');
    const date = new Date(item.scheduledAt + ':00+09:00');
    if (!Number.isFinite(date.getTime()) || date.getUTCFullYear() < 2000 || date.getUTCFullYear() > 2199 ||
      Utilities.formatDate(date, 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm") !== item.scheduledAt) throw new Error('実在する日時を入力してください。');
  }
  if (['予定確定', '実施済み', '結果待ち', '決定'].includes(item.status) && !item.scheduledAt) throw new Error('このステータスには顔合わせ日時が必要です。');
  if (item.slackUrl && !/^https:\/\/(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)?slack\.com\/(?:archives|client)\/[^\s<>"\\]+$/i.test(item.slackUrl)) {
    throw new Error('Slackのチャンネル・メッセージ・スレッドのHTTPS URLを入力してください。');
  }
  if (item.meetUrl && !validMeetUrl_(item.meetUrl)) throw new Error('Google MeetのHTTPS URLを入力してください。');
  if (item.id && !/^[0-9a-f-]{36}$/i.test(item.id)) throw new Error('IDが正しくありません。');
  if (item.id && (!Number.isInteger(input.version) || input.version < 1)) throw new Error('バージョンが正しくありません。');
  item.version = input.version;
  return item;
}

function validMeetUrl_(url) {
  return /^https:\/\/meet\.google\.com\/[a-z]{3}-[a-z]{4}-[a-z]{3}(?:\?[^\s<>"\\#]*)?$/i.test(url);
}

function saveInterview(input) {
  const email = requireUser_();
  const item = validate_(input);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const store = storage_(true);
    let previous;
    let rowNumber;
    if (item.id) {
      const found = rows_(store.sheet).find(row => String(row.values[0]) === item.id);
      if (!found) throw new Error('この記録が見つかりません。一覧を再読み込みしてください。');
      previous = fromRow_(found.values);
      rowNumber = found.row;
      if (previous.version !== item.version) throw new Error('CONFLICT: 他の人が更新しました。入力内容を控え、閉じて再読み込みした後、最新の記録を開いてください。');
    }
    const now = new Date().toISOString();
    const row = [previous ? previous.id : Utilities.getUuid(), item.name, item.scheduledAt, item.status,
      item.afterMemo, item.otherMemo, item.slackUrl, previous ? previous.version + 1 : 1,
      previous ? previous.createdAt : now, previous ? previous.createdBy : email, now, email, item.meetUrl];
    // RAWで書き込み、メモ先頭の「=」等を数式として実行させない。
    if (previous) {
      Sheets.Spreadsheets.Values.update({values: [row]}, store.id, "'" + CONFIG.sheet + "'!A" + rowNumber + ':M' + rowNumber, {valueInputOption: 'RAW'});
    } else {
      Sheets.Spreadsheets.Values.append({values: [row]}, store.id, "'" + CONFIG.sheet + "'!A:M", {valueInputOption: 'RAW', insertDataOption: 'OVERWRITE'});
    }
    return fromRow_(row);
  } finally { lock.releaseLock(); }
}

function requestSheet_() {
  const store = storage_(true);
  const ss = SpreadsheetApp.openById(store.id);
  let sheet = ss.getSheetByName('改善要望');
  if (!sheet) {
    sheet = ss.insertSheet('改善要望');
    sheet.getRange(1, 1, 1, 5).setValues([['ID','投稿内容','投稿日時','投稿者','状態']]);
    sheet.setFrozenRows(1);
  }
  return {id: store.id, sheet: sheet};
}
function listFeatureRequests() {
  requireUser_();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const store = requestSheet_();
    const count = store.sheet.getLastRow() - 1;
    return count < 1 ? [] : store.sheet.getRange(2,1,count,5).getValues().map(r => ({id:String(r[0]),text:String(r[1]),createdAt:String(r[2]),createdBy:String(r[3]),status:String(r[4])})).reverse();
  } finally {lock.releaseLock();}
}
function postFeatureRequest(text) {
  const email = requireUser_();
  if (typeof text !== 'string' || !text.trim() || text.length > 10000) throw new Error('改善内容を1〜10000文字で入力してください。');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const store = requestSheet_();
    Sheets.Spreadsheets.Values.append({values:[[Utilities.getUuid(),text.trim(),new Date().toISOString(),email,'未確認']]},store.id,"'改善要望'!A:E",{valueInputOption:'RAW',insertDataOption:'OVERWRITE'});
    return true;
  } finally {lock.releaseLock();}
}
