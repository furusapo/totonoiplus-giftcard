const {test} = require('node:test');
const assert = require('node:assert/strict');
const {readFileSync} = require('node:fs');
const {join} = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');

function sandbox() {
  const account = 'store@example.test';
  let active = account;
  let held = false;
  const headers = '送信日時,シリアル番号,デザイン,発行日,有効期限,電話番号,発行担当者,状態,使用日時,使用スタッフ,使用メモ'.split(',');
  const sheets = new Map();
  function addSheet(name, rows = []) {
    const sheet = {
      rows,
      getDataRange: () => ({getValues: () => rows.map(row => [...row])}),
      getLastRow: () => rows.length,
      getLastColumn: () => Math.max(0, ...rows.map(row => row.length)),
      appendRow: row => rows.push([...row]),
      setFrozenRows() {},
      autoResizeColumns() {},
      getRange(row, column, height = 1, width = 1) {
        if (row === 'A1') return {getValue: () => rows[0][0]};
        function setValues(values) {
          for (let r = 0; r < height; r++) {
            const target = rows[row + r - 1] ??= [];
            for (let c = 0; c < width; c++) target[column + c - 1] = values[r][c];
          }
        }
        return {
          getValues: () => Array.from({length:height}, (_, r) =>
            Array.from({length:width}, (_, c) => rows[row + r - 1]?.[column + c - 1] ?? '')),
          setValues,
          setValue: value => setValues([[value]]),
          clearContent: () => setValues([['']]),
          setNumberFormats() {},
          setFontWeight() {}
        };
      }
    };
    sheets.set(name, sheet);
    return sheet;
  }
  const card = (serial, expiry, status) => ['', serial, 'デザイン1', '2025/1/1', expiry, '仮電話', '仮担当', status, '', '', '内部備考'];
  addSheet('発行履歴', [headers, card('TG-00049', '2090/1/1', '未使用')]);
  addSheet('操作履歴', [['履歴ID'], ['production']]);
  const issued = addSheet('検証_発行履歴', [[...headers],
    card('TG-00001', '2090/1/1', '未使用'),
    card('TG-00002', '2025年1月1日', '未使用'),
    card('TG-00003', '2090/1/1', '利用済')]);
  const context = vm.createContext({
    Date, console,
    SpreadsheetApp: {openById: () => ({getSheetByName: name => sheets.get(name), insertSheet: addSheet}), flush() {}},
    Session: {getActiveUser: () => ({getEmail: () => active})},
    PropertiesService: {getScriptProperties: () => ({getProperty: key => ({
      GIFTCARD_TEST_SPREADSHEET_ID: 'test', GIFTCARD_STORE_EMAIL: account,
      GIFTCARD_LOOKUP_SECRET: 'unit-test-secret-not-a-real-key-0000'
    })[key]})},
    ContentService: {MimeType:{JSON:'json', JAVASCRIPT:'js'}, createTextOutput: content => ({
      getContent: () => content, setMimeType() {return this;}
    })},
    LockService: {getScriptLock: () => ({
      waitLock: () => { assert.equal(held, false); held = true; },
      hasLock: () => held,
      releaseLock: () => { assert.equal(held, true); held = false; }
    })},
    Utilities: {
      DigestAlgorithm: {SHA_256:'sha256'},
      computeDigest: (algorithm, value) => crypto.createHash(algorithm).update(value).digest(),
      computeHmacSha256Signature: (value, key) => crypto.createHmac('sha256', key).update(value).digest(),
      base64EncodeWebSafe: value => Buffer.from(value).toString('base64url'),
      getUuid: crypto.randomUUID,
      formatDate: (date, _, pattern) => {
        const value = new Date(date.getTime() + 9 * 3600 * 1000).toISOString().replace('T', ' ');
        if (pattern === 'yyyy/MM/dd') return value.slice(0, 10).replaceAll('-', '/');
        return value.slice(0, pattern.length);
      }
    }
  });
  for (const name of ['コード.js', '当日キャンセル.js']) {
    vm.runInContext(readFileSync(join(__dirname, '..', 'gas', name), 'utf8'), context);
  }
  context.setupGiftcardCancellationSandbox();
  const normal = value => JSON.parse(JSON.stringify(value));
  const get = parameter => JSON.parse(context.doGet({parameter}).getContent());
  const staff = params => normal(context.staffRequest(params));
  const serial = 'TG-00001';
  const lookup = staff({mode:'cancellation_token', serial}).token;
  const check = (code = lookup, number = serial) => JSON.parse(context.doPost({
    parameter:{}, postData:{contents:JSON.stringify({action:'checkCancellation', serial:number, lookup:code})}
  }).getContent());
  const input = overrides => ({
    mode:'cancellation_write', action:'register', operator:'テスト担当', serial, requestId:crypto.randomUUID(),
    date:'2025-04-01', time:'12:00', cancelledAt:'2025-04-01T09:00', room:'テスト室', amount:'6500', ...overrides
  });
  return {issued, sheets, serial, staff, get, check, input, setAccount: value => {active = value;}};
}

test('公開照会は明細の認証を要求し、未精算の日付・金額だけを返す', () => {
  const {staff, check, input, issued, get, serial} = sandbox();
  assert.equal(check().cancellations.total, 0);
  staff(input());
  assert.equal(issued.rows[1][7], '未使用');
  assert.deepEqual(check().cancellations, {status:'verified', items:[{date:'2025-04-01', amount:6500}], total:6500});
  assert.equal(check('x'.repeat(43)).cancellations.status, 'verification_required');
  assert.equal(check(undefined, 'TG-00002').cancellations.status, 'verification_required');
  assert.deepEqual(Object.keys(get({mode:'check', serial})).sort(),
    ['cancellations','design','expiry','found','serial','status']);
  assert.equal(get({mode:'check', serial:'TG-00099'}).code, 'not_found');
  assert.equal(get({mode:'check', serial:'TG-00002'}).status, '期限切れ');
  assert.equal(get({mode:'check', serial:'TG-00003'}).status, '利用済');
});

test('複数件の合計、訂正履歴、精算・免除、再送と二重処理の防止', () => {
  const {staff, check, input, serial} = sandbox();
  const first = input({reservation:'test-a'});
  const {id} = staff(first);
  assert.equal(staff(first).id, id);
  assert.throws(() => staff({...first, amount:'999'}), /操作ID/);
  assert.throws(() => staff(input({reservation:'test-a', id})), /登録済み/);
  const second = input({date:'2025-04-02', cancelledAt:'2025-04-02T09:30', amount:'2200'});
  const another = staff(second).id;
  assert.equal(check().cancellations.total, 8700);
  const edit = input({action:'correct', id, version:first.requestId, reason:'金額の入力誤り', amount:'7000', reservation:'test-a'});
  staff(edit);
  assert.equal(check().cancellations.total, 9200);
  const settle = input({action:'settle', id, version:edit.requestId});
  staff(settle);
  staff(settle);
  assert.throws(() => staff({...settle, requestId:crypto.randomUUID()}), /履歴が更新/);
  assert.equal(check().cancellations.total, 2200);
  const waiver = input({action:'waive', id:another, version:second.requestId, reason:'店舗判断'});
  staff(waiver);
  assert.equal(check().cancellations.total, 0);
  const {events} = staff({mode:'cancellation_list', serial});
  assert.equal(events.length, 5);
  assert.deepEqual(events.filter(row => row[0] === id).map(row => row[9]), [6500, 7000, 7000]);
});

test('無効入力・権限外操作・障害と検証シートの取り違えを拒否する', () => {
  const {staff, check, input, get, serial, sheets, setAccount} = sandbox();
  assert.throws(() => staff(input({amount:'-1'})), /整数円/);
  assert.throws(() => staff(input({date:'2025-02-30'})), /キャンセル日時/);
  assert.throws(() => staff(input({cancelledAt:'2025-04-02T09:30'})), /キャンセル日時/);
  assert.throws(() => staff(input({operator:'=1+1'})), /入力内容/);
  setAccount('outsider@example.test');
  assert.throws(() => staff(input()), /ログイン/);
  setAccount('');
  assert.throws(() => staff({mode:'staff_search', serial}), /ログイン/);
  assert.equal(get({mode:'staff_search', serial}).ok, false);
  sheets.delete('検証_当日キャンセル管理');
  assert.equal(check().cancellations.status, 'unavailable');
  sheets.delete('検証_発行履歴');
  assert.equal(get({mode:'check', serial}).code, 'unavailable');
});

test('従来の発行・在庫・検索・使用・使用取消', () => {
  const {get, staff, check, sheets} = sandbox();
  assert.equal(get({action:'stock'}).stock[1], 47);
  const issue = get({data:JSON.stringify({requests:[{design:1, count:1}], expireDate:'2090/1/1'})});
  assert.equal(issue.ok, true);
  const [serial] = issue.serials;
  assert.equal(serial, 'TG-00004');
  assert.equal(staff({mode:'staff_search', serial}).card.status, '未使用');
  assert.equal(staff({mode:'staff_use', serial, staff:'仮担当'}).ok, true);
  assert.equal(get({mode:'check', serial}).status, '利用済');
  assert.equal(staff({mode:'staff_cancel_use_v2', serial, reasonCategory:'操作ミス',
    reasonDetail:'検証用として入力した使用処理をこの操作で取り消します',
    operator:'操作担当', reviewer:'確認担当', contentConfirmed:true, auditConfirmed:true}).ok, true);
  assert.equal(get({mode:'check', serial}).status, '未使用');
  assert.equal(sheets.get('検証_操作履歴').rows.length, 2);
  assert.equal(check(undefined, serial).cancellations.status, 'verification_required');
  assert.equal(get({mode:'check', serial:'TG-00049'}).code, 'not_found');
  assert.deepEqual(sheets.get('操作履歴').rows, [['履歴ID'], ['production']]);
  assert.equal(sheets.get('発行履歴').rows.length, 2);
  assert.equal(sheets.get('発行履歴').rows[1][7], '未使用');
});
