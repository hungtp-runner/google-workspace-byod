const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');
const source = fs.readFileSync(path.join(__dirname, '../src/byod.gs'), 'utf8');

function mobile(overrides = {}) {
  return { email: ['owner@example.com'], type: 'IOS_SYNC', serialNumber: 'DEMO-001', resourceId: 'resource-demo', deviceId: 'device-demo', status: 'PENDING', ...overrides };
}
function callback(action = 'pd_user_done', value = 'user_done_2') {
  return {
    relay_secret: 'mock-relay-secret', request_id: 'mock-request-0001',
    payload: { type: 'block_actions', actions: [{ action_id: action, value }], user: { id: 'U_OWNER' }, channel: { id: 'C_SUPPORT' }, message: { ts: '100.001', blocks: [] } },
  };
}
function fixture(options = {}) {
  const props = {
    CUSTOMER_ID: 'C_DEMO', RELAY_SECRET: 'mock-relay-secret', ADMIN_USER_IDS: 'U_ADMIN',
    INFRA_SHEET_ID: 'infra-demo', ISO_SHEET_ID: 'intake-demo', CHANNEL_SUPPORT: 'C_SUPPORT', CHANNEL_ADMIN: 'C_ADMIN',
    ...options.properties,
  };
  const record = Array(22).fill('');
  Object.assign(record, { 2: 'owner@example.com', 7: 'iOS', 9: 'DEMO-001', 10: 'New', 14: 'In Progress' });
  if (options.record) Object.assign(record, options.record);
  const calls = { list: [], action: [], remove: [], handler: [], slack: [], writes: [], locks: 0, releases: 0 };
  const cache = new Map();
  const sheet = {
    getLastRow: () => 3,
    getRange: (row, col, numRows, numCols) => ({
      getValue: () => (options.history && row === 2 ? options.history : record)[col - 1],
      getValues: () => [(options.history && row === 2 ? options.history : record).slice(col - 1, col - 1 + (numCols || 1))],
      setValue: value => { calls.writes.push({ row, col, value }); (options.history && row === 2 ? options.history : record)[col - 1] = value; },
    }),
  };
  const context = {
    Logger: { log() {} },
    PropertiesService: { getScriptProperties: () => ({
      getProperties: () => props, getProperty: key => props[key] || '',
      setProperty: (key, value) => { props[key] = value; },
      setProperties: values => Object.assign(props, values),
      deleteProperty: key => { delete props[key]; },
    }) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: text => ({ getContent: () => text, setMimeType() { return this; } }) },
    CacheService: { getScriptCache: () => ({ get: key => cache.get(key), put: (key, value) => cache.set(key, value) }) },
    LockService: { getScriptLock: () => ({ tryLock: () => { calls.locks++; return options.locked !== false; }, releaseLock: () => calls.releases++ }) },
    SpreadsheetApp: { openById: () => ({ getSheetByName: () => sheet }) },
    Utilities: { formatDate: () => '2026-01-01' },
    UrlFetchApp: { fetch: () => { throw new Error('Unexpected fetch; network disabled'); } },
    AdminDirectory: { Mobiledevices: {
      list: (customer, params) => { calls.list.push({ customer, params }); return options.list ? options.list(params) : { mobiledevices: [] }; },
      action: (body, customer, id) => { calls.action.push({ body, customer, id }); if (options.actionFails) throw Error('API failed'); },
      remove: (customer, id) => { calls.remove.push({ customer, id }); if (options.removeFails) throw Error('API failed'); },
    } },
  };
  vm.createContext(context);
  vm.runInContext(source, context);
  context.findSlackID = () => options.owner === undefined ? 'U_OWNER' : options.owner;
  context.findNameBySlackID = () => 'Demo Operator';
  context.callSlackAPI = (endpoint, payload) => { calls.slack.push({ endpoint, payload }); return { ok: true, ts: '100.' + calls.slack.length }; };
  if (!options.realLogic) context.handleLogicSync = (...args) => calls.handler.push(args);
  return {
    context, calls, sheet, record, props, cache,
    post: value => JSON.parse(context.doPost({ postData: { contents: JSON.stringify(value) } }).getContent()),
  };
}

test('raw unauthenticated callback is rejected before services', () => {
  const f = fixture();
  assert.equal(f.post(callback().payload).code, 401);
  assert.equal(f.calls.locks, 0);
});
test('missing relay configuration fails closed', () => assert.equal(fixture({ properties: { RELAY_SECRET: '' } }).post(callback()).code, 500));
test('malformed JSON returns application 400', () => {
  const f = fixture();
  assert.equal(JSON.parse(f.context.doPost({ postData: { contents: '{' } }).getContent()).code, 400);
});
test('invalid request identifier is rejected', () => {
  const f = fixture(); const body = callback(); body.request_id = 'x';
  assert.equal(f.post(body).code, 400);
});
test('pd_ action prefix is normalized before dispatch', () => {
  const f = fixture(); assert.equal(f.post(callback()).code, 200);
  assert.equal(f.calls.handler[0][1], 'user_done');
  assert.equal(f.calls.handler[0][2], 2);
});
for (const [name, options] of [
  ['unknown owner', { owner: null }], ['different owner', { owner: 'U_OTHER' }],
  ['terminal row', { record: { 14: 'Done' } }], ['deleted row', { record: { 14: 'Deleted' } }],
  ['delete request cannot install', { record: { 10: 'Delete' } }],
]) {
  test('authorization rejects ' + name, () => {
    const f = fixture(options); assert.equal(f.post(callback()).code, 403);
    assert.equal(f.calls.handler.length, 0); assert.equal(f.calls.releases, 1);
  });
}
test('owner action from wrong channel is denied', () => {
  const f = fixture(); const body = callback(); body.payload.channel.id = 'C_ADMIN';
  assert.equal(f.post(body).code, 403);
});
test('admin action requires an allowlisted actor and admin channel', () => {
  const f = fixture(); const body = callback('pd_infra_done', 'infra_done_2');
  body.payload.channel.id = 'C_ADMIN';
  assert.equal(f.post(body).code, 403);
  body.payload.user.id = 'U_ADMIN';
  assert.equal(f.post(body).code, 200);
});
test('Change verification waits for old device removal confirmation', () => {
  const f = fixture({ record: { 10: 'Change' } });
  assert.equal(f.post(callback()).code, 403);
  f.props.SWAP_REMOVED_2 = 'true';
  assert.equal(f.post(callback()).code, 200);
});
test('forged save-device modal from a regular user is denied', () => {
  const f = fixture(); const body = callback();
  body.payload = { type: 'save_device_id', row: 2, device_id: 'device-demo', user_id: 'U_OWNER', channel: 'C_ADMIN' };
  assert.equal(f.post(body).code, 403);
  assert.equal(f.calls.writes.length, 0);
});
test('iOS serial-retry modal cannot act for another requester', () => {
  const f = fixture({ record: { 10: 'Delete' } }); const body = callback();
  body.payload = { type: 'ios_delete_serial_retry', row: 2, new_serial: 'DEMO-001', user_id: 'U_OTHER', channel: 'C_SUPPORT' };
  assert.equal(f.post(body).code, 403);
  assert.equal(f.calls.list.length, 0);
});
for (const [action, value] of [['pd_user_done', 'user_done_1'], ['pd_user_done', 'user_done_99'], ['pd_user_done', 'infra_done_2'], ['pd_[', 'anything_2'], ['pd_android_select_device', 'android_select_-1_2']]) {
  test('invalid row/action combination fails: ' + value, () => {
    const f = fixture(); assert.notEqual(f.post(callback(action, value)).code, 200);
    assert.equal(f.calls.handler.length, 0);
  });
}
test('handler exception does not poison retry cache', () => {
  const f = fixture(); f.context.handleLogicSync = () => { throw Error('temporary'); };
  assert.equal(f.post(callback()).code, 502); assert.equal(f.cache.size, 0);
  f.context.handleLogicSync = () => {};
  assert.equal(f.post(callback()).code, 200); assert.equal(f.calls.releases, 2);
});
test('successful callback is deduplicated for same request id', () => {
  const f = fixture(); f.post(callback());
  assert.equal(f.post(callback()).status, 'duplicate'); assert.equal(f.calls.handler.length, 1);
});
test('busy lock is retryable', () => {
  const f = fixture({ locked: false }); assert.equal(f.post(callback()).retryable, true);
  assert.equal(f.calls.handler.length, 0); assert.equal(f.calls.releases, 0);
});
test('iOS approve locates exact device on second page', () => {
  const f = fixture({ list: params => params.pageToken ? { mobiledevices: [mobile()] } : { nextPageToken: 'next' } });
  assert.equal(f.context.approveIOSDevice('owner@example.com', 'DEMO-001').deviceId, 'device-demo');
  assert.equal(f.calls.list.length, 2); assert.equal(f.calls.action[0].id, 'resource-demo');
});
test('already-approved iOS is a no-op', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile({ status: 'APPROVED' })] }) });
  assert.equal(f.context.approveIOSDevice('owner@example.com', 'DEMO-001').alreadyApproved, true);
  assert.equal(f.calls.action.length, 0);
});
test('ambiguous iOS serial prevents deletion', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile(), mobile({ resourceId: 'duplicate' })] }) });
  assert.equal(f.context.deleteIOSDeviceBySerial('owner@example.com', 'DEMO-001'), false);
  assert.equal(f.calls.remove.length, 0);
});
test('exact email is checked independently of query results', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile({ email: ['other@example.com'] })] }) });
  assert.equal(f.context.deleteIOSDeviceBySerial('owner@example.com', 'DEMO-001'), false);
  assert.equal(f.calls.remove.length, 0);
});
test('empty serial never matches an iOS device missing serial', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile({ serialNumber: '' })] }) });
  assert.equal(f.context.deleteIOSDeviceBySerial('owner@example.com', ''), false);
  assert.equal(f.calls.list.length, 0);
});
test('blank device id cannot resolve to a missing id', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile({ deviceId: '' })] }) });
  assert.equal(f.context.findResourceIdByDeviceId('owner@example.com', ''), null);
  assert.equal(f.calls.list.length, 0);
});
test('duplicate device ids require manual review', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile(), mobile({ resourceId: 'duplicate' })] }) });
  assert.equal(f.context.findResourceIdByDeviceId('owner@example.com', 'device-demo'), null);
});
test('single pending Android approval is scoped to owner', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile({ type: 'ANDROID' }), mobile({ type: 'ANDROID', email: ['other@example.com'] })] }) });
  assert.equal(f.context.approveAndroidDevice('owner@example.com').count, 1);
  assert.equal(f.calls.action.length, 1);
});
test('multiple Android candidates are returned without approving', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile({ type: 'ANDROID' }), mobile({ type: 'ANDROID', resourceId: 'second' })] }) });
  assert.equal(f.context.approveAndroidDevice('owner@example.com').count, 2);
  assert.equal(f.calls.action.length, 0);
});
test('list failure never triggers deletion', () => {
  const f = fixture({ list: () => { throw Error('permission'); } });
  assert.equal(f.context.deleteDeviceFromGWS('owner@example.com', 'device-demo'), false);
  assert.equal(f.calls.remove.length, 0);
});
test('pagination failure after a match prevents mutation', () => {
  const f = fixture({ list: params => { if (params.pageToken) throw Error('second page'); return { mobiledevices: [mobile()], nextPageToken: 'next' }; } });
  assert.equal(f.context.deleteIOSDeviceBySerial('owner@example.com', 'DEMO-001'), false);
  assert.equal(f.calls.remove.length, 0);
});
test('repeated pagination token fails closed', () => {
  const f = fixture({ list: () => ({ mobiledevices: [mobile()], nextPageToken: 'same' }) });
  assert.equal(f.context.approveIOSDevice('owner@example.com', 'DEMO-001'), null);
  assert.equal(f.calls.action.length, 0); assert.equal(f.calls.list.length, 2);
});
test('mobile approval API failure is distinguished from no candidate', () => {
  const f = fixture({ actionFails: true, list: () => ({ mobiledevices: [mobile({ type: 'ANDROID' })] }) });
  assert.equal(f.context.approveAndroidDevice('owner@example.com').error, true);
});
test('stale cached Android selection is revalidated before approval', () => {
  const f = fixture({ realLogic: true, record: { 7: 'Android' } });
  f.props.ANDROID_PENDING_2 = JSON.stringify([{ resourceId: 'stale', deviceId: 'stale', model: 'Demo' }]);
  assert.equal(f.post(callback('pd_android_select_device', 'android_select_0_2')).code, 200);
  assert.equal(f.calls.action.length, 0);
});
test('unsupported desktop form does not acquire a lock or mutate state', () => {
  const f = fixture({ record: { 7: 'Windows' } }); f.context.processNewRequest(f.sheet, 2);
  assert.equal(f.calls.locks, 0); assert.equal(f.calls.writes.length, 0);
});
test('unknown request type does not become a New request', () => {
  const f = fixture({ record: { 10: 'Delete-ish' } }); f.context.processNewRequest(f.sheet, 2);
  assert.equal(f.calls.locks, 0);
});
test('maskSerial tolerates nonstring values', () => assert.equal(fixture().context.maskSerial(123456), '123***'));
test('freezing Slack blocks preserves original data', () => {
  const f = fixture(); const blocks = [{ type: 'section', text: { type: 'mrkdwn', text: 'demo' } }, { type: 'actions', elements: [] }];
  const frozen = f.context.freezeMessage(blocks, 'Done');
  assert.equal(blocks.length, 2); assert.equal(frozen.some(b => b.type === 'actions'), false);
});

test('New form submits enrollment guide without Google mutation', () => {
  const f = fixture();
  f.context.processNewRequest(f.sheet, 2);
  assert.ok(f.calls.slack.some(c => c.payload.text?.includes('Please install Work Profile')));
  assert.equal(f.calls.action.length, 0);
  assert.equal(f.calls.remove.length, 0);
  assert.equal(f.calls.releases, 1);
});
function activeHistory() {
  const history = Array(22).fill('');
  Object.assign(history, { 2: 'owner@example.com', 7: 'iOS', 9: 'OLD-SERIAL', 13: 'Approved', 14: 'Done', 17: 'device-old' });
  return history;
}
test('Change form removes exact old device before sending enrollment guide', () => {
  const f = fixture({ history: activeHistory(), record: { 10: 'Change' }, list: () => ({ mobiledevices: [mobile({ serialNumber: 'OLD-SERIAL' })] }) });
  f.context.processNewRequest(f.sheet, 3);
  assert.equal(f.calls.remove.length, 1);
  assert.equal(f.props.SWAP_REMOVED_3, 'true');
  assert.ok(f.calls.slack.some(c => c.payload.text?.includes('Please install Work Profile')));
});
test('Change removal failure holds enrollment guide for manual handling', () => {
  const f = fixture({ history: activeHistory(), record: { 10: 'Change' }, removeFails: true, list: () => ({ mobiledevices: [mobile({ serialNumber: 'OLD-SERIAL' })] }) });
  f.context.processNewRequest(f.sheet, 3);
  assert.equal(f.calls.slack.some(c => c.payload.text?.includes('Please install Work Profile')), false);
  assert.ok(f.calls.slack.some(c => JSON.stringify(c.payload).includes('pd_swap_removed_skip')));
});
test('Delete form removes only the matched active device and records deletion', () => {
  const f = fixture({ history: activeHistory(), record: { 9: 'OLD-SERIAL', 10: 'Delete' }, list: () => ({ mobiledevices: [mobile({ serialNumber: 'OLD-SERIAL' })] }) });
  f.context.processNewRequest(f.sheet, 3);
  assert.equal(f.calls.remove.length, 1);
  assert.ok(f.calls.writes.some(w => w.row === 3 && w.col === 15 && w.value === 'Deleted'));
});
test('Delete form with mismatched serial never calls the device API', () => {
  const f = fixture({ history: activeHistory(), record: { 10: 'Delete' } });
  f.context.processNewRequest(f.sheet, 3);
  assert.equal(f.calls.list.length, 0);
  assert.equal(f.calls.remove.length, 0);
});
