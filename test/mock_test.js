// node test/mock_test.js
// runtime.js（GASの代わり）の上で gas/Code.gs を動かし、主な流れを確かめる
const fs = require('fs'), path = require('path'), assert = require('assert'), crypto = require('crypto');
const { makeGasRuntime, sha256 } = require('../runtime.js');

// SHA-256 の自前実装を Node の crypto と照合
['', 'abc', 'あいう', 'x'.repeat(1000)].forEach(t =>
  assert.strictEqual(Buffer.from(sha256([...Buffer.from(t, 'utf8')])).toString('hex'), crypto.createHash('sha256').update(t).digest('hex')));

const mem = {};
Object.assign(global, makeGasRuntime({ get: k => mem[k], set: (k, v) => { mem[k] = v; } }, () => 'staff@example.org'));
global.ContentService = { MimeType: { JSON: 'json' }, createTextOutput: s => ({ setMimeType: () => s }) };
let clock = new Date('2026-11-16T09:40:00+09:00');
const RD = Date;
global.Date = class extends RD { constructor(...a) { a.length ? super(...a) : super(clock.getTime()); } static now() { return clock.getTime(); } };
const at = s => { clock = new RD('2026-11-16T' + s + ':00+09:00'); };
eval(fs.readFileSync(path.join(__dirname, '..', 'gas', 'Code.gs'), 'utf8'));
setup();

// きました／かえります
assert.strictEqual(press('D1', 'U01', 'out').action, 'notyet');           // 来る前に「かえります」
assert.strictEqual(press('D1', 'U01', 'in').action, 'in');
assert.strictEqual(press('D1', 'U01', 'in').action, 'already');
at('11:00'); assert.strictEqual(press('D1', 'U01', 'out').action, 'early'); // 帰りの受付（15:00）より前
at('15:05'); assert.strictEqual(press('D1', 'U01', 'out').action, 'out');
assert.strictEqual(press('D1', 'U01', 'out').action, 'already');
at('15:06'); assert.strictEqual(undoTap('D1', 'U01', 'out'), true);
assert.strictEqual(press('D1', 'U01', 'out').action, 'out');
assert.throws(() => press('D1', 'U01', 'x'), /えらんでね/);
assert.deepStrictEqual(staffSetTime('D1', 'U02', '2026-11-16', 'in', '9:05'), { time: '09:05' });
addVital('H1', 'U01', { scene: '朝', time: '07:10', temp: '36.4', bpHigh: '120', bpLow: '78', pulse: '70', spo2: '98' });
addVital('D1', 'U01', { scene: '昼', temp: '36.8' });
const b = getBoard('D1');
assert.strictEqual(b.users.length, 8);
assert.strictEqual(b.users[0].vitals.length, 2);                // ホームの朝＋通所の昼
assert.deepStrictEqual(getVitalHistory('U01', 7).map(v => v.site), ['生活介護', 'ホームA']);

// 活動の記録（上書き）
saveActivity('D1', 'U01', '2026-11-16', { meal: 'ぜんぶ', work: 'さんぽ', body: 'げんき', note: 'x' });
saveActivity('D1', 'U01', '2026-11-16', { meal: 'ぜんぶ たべた', work: 'さんぽ', body: 'げんき', note: '公園まで散歩しました。' });
assert.strictEqual(_sheets['活動記録'].d.length, 2);
assert.strictEqual(getBoard('D1').users[0].activity.meal, 'ぜんぶ たべた');

// 電子サイン
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const v = getSignView('D1', 'U01', '2026-11-16');
assert.ok(v.snapshot.includes('"来た":"09:40"') && v.snapshot.includes('"帰った":"15:06"') && v.snapshot.includes('公園まで散歩'));
assert.throws(() => saveSign('D1', 'U01', '2026-11-16', { snapshot: v.snapshot, image: PNG, signer: '職員の代筆' }), /理由/);
assert.throws(() => saveSign('D1', 'U01', '2026-11-16', { snapshot: v.snapshot, image: 'data:image/jpeg;base64,AA', signer: '本人' }), /画像/);
assert.throws(() => saveSign('D1', 'U01', '2026-11-16', { snapshot: v.snapshot.replace('15:06', '15:30'), image: PNG, signer: '本人' }), /記録が変わりました/);
const r = saveSign('D1', 'U01', '2026-11-16', { snapshot: v.snapshot, image: PNG, signer: '本人', device: 'test' });
assert.match(r.hash, /^[0-9a-f]{64}$/);
const g = getSign(r.id);
assert.strictEqual(g.intact, true);
assert.strictEqual(g.image, PNG);                                // 画像がそのまま戻る
assert.strictEqual(getBoard('D1').users[0].signs.length, 1);

// 確認内容を書きかえると、ハッシュが合わなくなる
const sh = _signSheet();
const row = sh.d.findIndex(x => x[0] === r.id);
sh.d[row][8] = sh.d[row][8].replace('15:06', '15:30');
assert.strictEqual(getSign(r.id).intact, false);
sh.d[row][8] = sh.d[row][8].replace('15:30', '15:06');

// 取り消し（行は残り、一覧からは消える）
assert.throws(() => cancelSign(r.id, ''), /理由/);
cancelSign(r.id, 'テスト');
assert.strictEqual(getBoard('D1').users[0].signs.length, 0);
assert.ok(getSign(r.id).canceled.includes('テスト'));

// GitHub版からの入口（doPost）
PropertiesService.getScriptProperties().setProperty('API_KEY', 'k1');
const post = o => JSON.parse(doPost({ postData: { contents: JSON.stringify(o) } }));
assert.strictEqual(post({ key: 'x', fn: 'getSites' }).ok, false);
assert.strictEqual(post({ key: 'k1', fn: 'setup' }).ok, false);   // 一覧にない関数は呼べない
assert.strictEqual(post({ key: 'k1', fn: 'getSites' }).result.length, 3);

console.log('OK', sh.d.length - 1, 'signs,', _sheets['操作ログ'].d.length - 1, 'logs');
function _signSheet() { return _sheets['確認記録']; }
