function giftcardProduction_() {
  return PropertiesService.getScriptProperties().getProperty('GIFTCARD_ENVIRONMENT') === 'production';
}

function giftcardTabName_(name) {
  return giftcardProduction_() ? name : '検証_' + name;
}
const TEST_ISSUE_HEADERS = [
  '送信日時', 'シリアル番号', 'デザイン', '発行日', '有効期限', '電話番号',
  '発行担当者', '状態', '使用日時', '使用スタッフ', '使用メモ'
];
const SETTLEMENT_METHOD_HEADER = '精算方法';
const CANCELLATION_COLUMNS = [
  'キャンセルID', 'ギフトチケット管理番号', '予約ID', '対象予約日', '予約時間',
  'キャンセル日時', 'お部屋名', 'お部屋利用料金（税込）', 'キャンセル料率',
  'キャンセル料（税込）', '精算状況', '精算金額', '精算日', '登録日時',
  '登録担当者', '精算担当者', '備考', '免除・訂正理由', '更新担当者',
  '更新日時', '操作ID', '操作内容', '操作署名'
];

function giftcardSpreadsheet_() {
  const production = giftcardProduction_();
  const property = production ? 'GIFTCARD_PRODUCTION_SPREADSHEET_ID' : 'GIFTCARD_TEST_SPREADSHEET_ID';
  const id = PropertiesService.getScriptProperties().getProperty(property);
  if (!id) throw new Error('スプレッドシートが未設定です');
  const spreadsheet = SpreadsheetApp.openById(id);
  const issueSheet = spreadsheet.getSheetByName(giftcardTabName_('発行履歴'));
  const headers = issueSheet?.getRange(1, 1, 1, TEST_ISSUE_HEADERS.length).getValues()[0];
  if (!headers || TEST_ISSUE_HEADERS.some((header, index) => header !== headers[index])) {
    throw new Error('スプレッドシートの発行履歴を確認できません');
  }
  return spreadsheet;
}

function requireStoreAccount_() {
  const allowed = PropertiesService.getScriptProperties().getProperty('GIFTCARD_STORE_EMAIL');
  const active = Session.getActiveUser().getEmail();
  if (!allowed || !active || allowed.trim().toLowerCase() !== active.toLowerCase()) {
    throw new Error('店舗のGoogleアカウントでログインしてください');
  }
}

function staffPage_() {
  requireStoreAccount_();
  return HtmlService.createHtmlOutputFromFile('Staff')
    .setTitle('TOTONOI+｜スタッフ用')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function staffRequest(params) {
  requireStoreAccount_();
  return handleStaffRequest_(params);
}

function staffPagesRequest_(request) {
  const properties = PropertiesService.getScriptProperties();
  const expected = properties.getProperty('GIFTCARD_STAFF_PASSCODE_SHA256') || '';
  const passcode = request.passcode;
  if (!/^[a-f0-9]{64}$/.test(expected) || typeof passcode !== 'string' ||
      !/^[A-Za-z0-9_-]{24,128}$/.test(passcode)) {
    return jsonOutput_({ok:false, code:'staff_auth', message:'店舗の共通パスコードを確認してください'});
  }
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, passcode);
  const actual = Array.from(digest, byte => (byte & 255).toString(16).padStart(2, '0')).join('');
  let mismatch = 0;
  for (let index = 0; index < expected.length; index++) {
    mismatch |= expected.charCodeAt(index) ^ actual.charCodeAt(index);
  }
  if (mismatch) {
    return jsonOutput_({ok:false, code:'staff_auth', message:'店舗の共通パスコードを確認してください'});
  }

  try {
    if (request.params?.mode === 'staff_unlock') return jsonOutput_({ok:true});
    return jsonOutput_({ok:true, result:handleStaffRequest_(request.params)});
  } catch (error) {
    return jsonOutput_({ok:false, message:error.message});
  }
}

function handleStaffRequest_(params) {
  params = Object.assign({}, params);
  delete params.callback;
  switch (params.mode) {
    case 'staff_search': return JSON.parse(staffSearch_({parameter: params}).getContent());
    case 'staff_use': {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const result = JSON.parse(staffUse_({parameter: params}).getContent());
        SpreadsheetApp.flush();
        return result;
      } finally {
        lock.releaseLock();
      }
    }
    case 'staff_cancel_use_v2': return JSON.parse(staffCancelUseV2_({parameter: params}).getContent());
    case 'cancellation_list': return cancellationData_(params.serial);
    case 'cancellation_write': return writeCancellation_(params);
    default: throw new Error('操作を確認してください');
  }
}

function normalizeCancellationSerial_(serial) {
  const normalized = String(serial || '').trim().toUpperCase();
  if (!/^TG-\d{4,5}$/.test(normalized)) throw new Error('管理番号を確認してください');
  return normalized;
}

function cancellationSheet_() {
  const sheet = giftcardSpreadsheet_().getSheetByName(giftcardTabName_('当日キャンセル管理'));
  const headers = sheet ? sheet.getRange(1, 1, 1, CANCELLATION_COLUMNS.length).getValues()[0] : [];
  if (!sheet || CANCELLATION_COLUMNS.some((name, index) => headers[index] !== name)) {
    throw new Error('当日キャンセル管理シートを確認してください');
  }
  return sheet;
}

// 版ごとの全項目を1行に保存する。現在の状態は各キャンセルIDの最終行。
function cancellationRows_(sheet) {
  return sheet.getDataRange().getValues().slice(1).map(row => row.map(value =>
    value instanceof Date ? Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss') : value
  ));
}

function currentCancellationRows_(rows) {
  return Array.from(new Map(rows.map(row => [row[0], row])).values());
}

function cancellationData_(serial) {
  const normalized = normalizeCancellationSerial_(serial);
  const events = cancellationRows_(cancellationSheet_()).filter(row => row[1] === normalized);
  return {rows: currentCancellationRows_(events), events};
}

function customerCancellationNotice_(serial) {
  try {
    const normalized = normalizeCancellationSerial_(serial);
    const card = JSON.parse(checkGiftCard_({parameter:{serial:normalized}}).getContent());
    if (!card.found) return jsonOutput_({ok:false, code:'not_found'});
    const {rows} = cancellationData_(normalized);
    const pending = rows.filter(row => row[10] === '未精算');
    const pendingCancellationTotal = pending.reduce((total, row) => total + Number(row[9]), 0);
    if (!Number.isSafeInteger(pendingCancellationTotal) || pendingCancellationTotal < 0) {
      return jsonOutput_({ok:false, code:'unavailable'});
    }
    return jsonOutput_({ok:true, hasPendingCancellation:pending.length > 0, pendingCancellationTotal});
  } catch (error) {
    return jsonOutput_({ok:false, code:'unavailable'});
  }
}

function cancellationText_(value, limit, required) {
  const text = String(value || '').trim();
  if ((required && !text) || text.length > limit || /^[=+@-]/.test(text)) {
    throw new Error('入力内容を確認してください');
  }
  return text;
}

function validCancellationDate_(date) {
  if (!/^20\d\d-\d\d-\d\d$/.test(date)) return false;
  const parsed = new Date(date + 'T00:00:00Z');
  return !isNaN(parsed) && parsed.toISOString().slice(0, 10) === date;
}

function writeCancellation_(params) {
  const serial = normalizeCancellationSerial_(params.serial);
  const operator = cancellationText_(params.operator, 40, true);
  const action = params.action;
  const requestId = String(params.requestId || '');
  if (!/^[a-f0-9-]{36}$/.test(requestId)) throw new Error('操作IDを確認してください');
  const signatureInput = JSON.stringify(Object.keys(params).sort().map(key => [key, params[key]]));
  const signature = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, signatureInput));
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = cancellationSheet_();
    const rows = cancellationRows_(sheet);
    const replay = rows.find(row => row[20] === requestId);
    if (replay) {
      if (replay[22] !== signature) throw new Error('操作IDは別の操作に使用済みです');
      return {id: replay[0]};
    }

    const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
    const current = currentCancellationRows_(rows);
    const original = action === 'register' ? null : current.find(row => row[0] === params.id && row[1] === serial);
    if (action !== 'register' && (!original || original[10] !== '未精算' || original[20] !== params.version)) {
      throw new Error('履歴が更新されました。再検索して状態を確認してください');
    }
    let row;
    let settlementMethod = '';
    if (action === 'register' || action === 'correct') {
      const card = JSON.parse(checkGiftCard_({parameter: {serial}}).getContent());
      if (!card.found) throw new Error('ギフトチケットを確認できません');
      const reservation = cancellationText_(params.reservation, 100, false);
      const date = String(params.date || '');
      const time = String(params.time || '');
      const cancelledAt = String(params.cancelledAt || '').replace('T', ' ');
      const room = cancellationText_(params.room, 100, true);
      const amount = Number(params.amount);
      if (!validCancellationDate_(date) || !/^([01]\d|2[0-3]):[0-5]\d$/.test(time) ||
          !/^20\d\d-\d\d-\d\d ([01]\d|2[0-3]):[0-5]\d$/.test(cancelledAt) ||
          cancelledAt.slice(0, 10) !== date || cancelledAt > now) {
        throw new Error('キャンセル日時は予約日と同じ日本時間の日付で入力してください');
      }
      if (!/^\d{1,7}$/.test(String(params.amount || '')) || !Number.isSafeInteger(amount) || amount < 1) {
        throw new Error('税込のお部屋利用料金を正の整数円で入力してください');
      }
      const duplicate = current.some(item => (!original || item[0] !== original[0]) &&
        (reservation && item[2] ? item[2] === reservation :
          item[1] === serial && item[3] === date && item[4] === time && item[6] === room));
      if (duplicate) throw new Error('この予約は登録済みです。履歴を確認してください');
      row = [original ? original[0] : Utilities.getUuid(), serial, reservation, date, time,
        cancelledAt, room, amount, 1, amount, '未精算', '', '',
        original ? original[13] : now, original ? original[14] : operator, '',
        cancellationText_(params.memo, 500, false),
        action === 'correct' ? cancellationText_(params.reason, 500, true) : ''];
    } else if (action === 'settle' || action === 'waive') {
      row = original.slice(0, 18);
      if (action === 'settle') {
        settlementMethod = cancellationText_(params.settlementMethod, 60, params.settlementMethod !== undefined);
        row[10] = '精算済み';
        row[11] = row[9];
        row[12] = now;
        row[15] = operator;
      } else {
        row[10] = '免除済み';
        row[17] = cancellationText_(params.reason, 500, true);
      }
    } else {
      throw new Error('操作を確認してください');
    }
    row.push(operator, now, requestId, action, signature);
    if (settlementMethod) {
      const column = CANCELLATION_COLUMNS.length + 1;
      if (sheet.getMaxColumns() < column) sheet.insertColumnAfter(column - 1);
      const heading = sheet.getRange(1, column);
      const currentHeading = heading.getValue();
      if (currentHeading && currentHeading !== SETTLEMENT_METHOD_HEADER) {
        throw new Error('当日キャンセル管理シートの精算方法列を確認してください');
      }
      if (!currentHeading) {
        if (sheet.getLastColumn() >= column) {
          throw new Error('当日キャンセル管理シートの精算方法列を確認してください');
        }
        heading.setValue(SETTLEMENT_METHOD_HEADER);
      }
      row.push(settlementMethod);
    }
    const range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length);
    const numericColumns = [7, 8, 9, 11];
    range.setNumberFormats([row.map((_, index) => numericColumns.includes(index) ? '0.########' : '@')]);
    range.setValues([row]);
    SpreadsheetApp.flush();
    return {id: row[0]};
  } finally {
    lock.releaseLock();
  }
}

// 運用環境に対応したキャンセル管理タブを初期化する。
function initializeGiftcardCancellationSheet_() {
  const spreadsheet = giftcardSpreadsheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (spreadsheet.getSheetByName(giftcardTabName_('当日キャンセル管理'))) {
      cancellationSheet_();
      return;
    }
    const sheet = spreadsheet.insertSheet(giftcardTabName_('当日キャンセル管理'));
    const headers = [...CANCELLATION_COLUMNS, SETTLEMENT_METHOD_HEADER];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function setupGiftcardCancellationSandbox() {
  requireStoreAccount_();
  if (giftcardProduction_()) throw new Error('この関数は検証専用です');
  initializeGiftcardCancellationSheet_();
}

function setupGiftcardCancellationProduction() {
  requireStoreAccount_();
  if (!giftcardProduction_()) throw new Error('本番用の設定を確認してください');
  initializeGiftcardCancellationSheet_();
}
