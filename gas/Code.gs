/**
 * 利用記録（サンプル版 v4：電子サイン付き）
 *
 * 画面
 *  - 本人用（iPad・スマホ） : ウェブアプリURL?site=事業所ID
 *      「きました」か「かえります」をおす → じぶんの写真をおす → 「〇〇さん ですか？」はい → できあがり
 *  - 職員画面         : ウェブアプリURL?page=staff
 *      複数の端末（PC・スマホ・iPad）から同時に使える。時刻の修正、バイタル入力・参照
 *  - 帰りの確認       : ウェブアプリURL?page=sign&site=..&user=..&date=..
 *      職員画面から開く。今日の活動の記録を見せて、本人・家族・職員の代筆でサインしてもらう
 *
 * データ（法人共通の1つのスプレッドシート）
 *  - 利用者     : 法人で1人1つの利用者ID（ホームも通所も同じID）
 *  - 事業所     : ホーム・生活介護・B型など
 *  - 利用予定   : だれが、どの事業所に、何曜日に来るか
 *  - 利用記録   : 1人・1日・1事業所で1行（来た時刻・帰った時刻）
 *  - バイタル   : 測るたびに1行追加（どの事業所で、いつ、だれが測ったか）
 *  - 活動記録   : 1人・1日・1事業所で1行（ごはん・かつどう・からだ・連絡帳の文）。サインのときに見せる
 *  - 確認記録   : サイン1回で1行。確認時の画面の中身・サイン画像（ドライブ）・ハッシュ値
 *  - 操作ログ   : すべての書き込み・修正の記録
 *
 * 初回だけ setup() を実行してください。
 */

const SH = { SITE: '事業所', USER: '利用者', PLAN: '利用予定', REC: '利用記録', VIT: 'バイタル', ACT: '活動記録', SIGN: '確認記録', LOG: '操作ログ' };
const HEAD = {
  '事業所':   ['事業所ID', '事業所名', '種別', '提供開始', '提供終了', '帰り受付開始', '有効'],
  '利用者':   ['利用者ID', '氏名', '表示名（ひらがな）', 'マーク', '色', '写真ファイルID', '有効'],
  '利用予定': ['利用者ID', '事業所ID', '曜日', '表示順'],
  '利用記録': ['日付', '事業所ID', '利用者ID', '氏名',
               '来た時刻', '来た記録方法', '来た記録者',
               '帰った時刻', '帰った記録方法', '帰った記録者', '更新日時'],
  'バイタル': ['記録ID', '測定日', '測定時刻', '利用者ID', '氏名', '事業所ID', '場面',
               '体温', '血圧(上)', '血圧(下)', '脈拍', 'SpO2', 'メモ', '記録者', '登録日時', '削除'],
  '活動記録': ['日付', '事業所ID', '利用者ID', 'ごはん', 'かつどう', 'からだ', '連絡帳', '記録者', '更新日時'],
  '確認記録': ['確認ID', '日付', '事業所ID', '利用者ID', '氏名', '確認者', '確認者名・続柄', '代筆理由',
               '確認内容', 'サイン画像ID', 'ハッシュ(SHA-256)', '端末', '記録者', '登録日時', '取消'],
  '操作ログ': ['日時', '操作', '事業所ID', '利用者ID', '内容', '操作者']
};
const TZ = 'Asia/Tokyo';
const UNDO_SEC = 120;       // 本人の押しまちがいを「とりけす」できる時間
const SIGNERS = ['本人', '家族', '職員の代筆'];
let CALLER_ = '';           // doPost（GitHub版からの呼び出し）のときの記録者名

/* ================= ウェブアプリ ================= */

function doGet(e) {
  const p = (e && e.parameter) || {};
  const sites = readSites_();
  const site = sites.some(s => s.id === p.site) ? p.site : '';
  const page = p.page === 'staff' ? 'Staff' : p.page === 'sign' ? 'Sign' : 'Kiosk';
  const t = HtmlService.createTemplateFromFile(page);
  t.boot = JSON.stringify({ site: site, sites: sites, url: ScriptApp.getService().getUrl(), user: p.user || '', date: p.date || '' })
    .replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle(page === 'Staff' ? '利用記録（職員）' : page === 'Sign' ? 'かくにん' : 'きました・かえります')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ================= 初期設定 ================= */

function setup() {
  const ss = SpreadsheetApp.getActive();
  const sample = {
    '事業所': [
      ['D1', '生活介護', '通所', '09:45', '15:30', '15:00', true],
      ['D2', '就労B型', '通所', '09:45', '15:30', '15:00', true],
      ['H1', 'ホームA', 'ホーム', '', '', '', true]
    ],
    '利用者': [
      ['U01', '山田 太郎', 'やまだ たろう', '●', '#1E5AA8', '', true],
      ['U02', '鈴木 花子', 'すずき はなこ', '★', '#C25E00', '', true],
      ['U03', '田中 健二', 'たなか けんじ', '▲', '#2E7D32', '', true],
      ['U04', '伊藤 美紀', 'いとう みき', '■', '#8E3B8E', '', true],
      ['U05', '渡辺 悠斗', 'わたなべ ゆうと', '◆', '#B3261E', '', true],
      ['U06', '小林 彩', 'こばやし あや', '✿', '#00796B', '', true],
      ['U07', '加藤 俊', 'かとう しゅん', '●', '#C25E00', '', true],
      ['U08', '吉田 舞', 'よしだ まい', '★', '#1E5AA8', '', true]
    ],
    '利用予定': [
      ['U01', 'D1', '毎日', 1], ['U02', 'D1', '毎日', 2], ['U03', 'D1', '毎日', 3], ['U04', 'D1', '毎日', 4],
      ['U05', 'D1', '毎日', 5], ['U06', 'D1', '毎日', 6], ['U07', 'D1', '毎日', 7], ['U08', 'D1', '毎日', 8],
      // ホームAに住んでいて、日中は生活介護へ通う人
      ['U01', 'H1', '毎日', 1], ['U03', 'H1', '毎日', 2], ['U05', 'H1', '毎日', 3]
    ]
  };
  Object.keys(HEAD).forEach(name => {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (['利用記録', 'バイタル', '活動記録', '確認記録', '操作ログ'].indexOf(name) >= 0) {
      sh.getRange(1, 1, sh.getMaxRows(), HEAD[name].length).setNumberFormat('@'); // 文字のまま保存
      sh.getRange(1, 1, 1, HEAD[name].length).setFontWeight('bold');
    }
    if (sample[name]) sh.getRange(2, 1, sample[name].length, sample[name][0].length).setValues(sample[name]);
  });
}

/* ================= 画面から呼ぶ関数 ================= */

/** その日・その事業所の一覧（予定者＋記録＋その日のバイタル〈全事業所分〉） */
function getBoard(siteId, date) {
  date = date || today_();
  const site = readSites_().find(s => s.id === siteId);
  if (!site) throw new Error('事業所が見つかりません');
  const wd = weekdayOf_(date);
  const users = readUsers_();
  const plans = readTable_(SH.PLAN).filter(p =>
    p['事業所ID'] === siteId && (p['曜日'].indexOf('毎日') >= 0 || p['曜日'].indexOf(wd) >= 0));
  const recs = readTable_(SH.REC).filter(r => r['日付'] === date && r['事業所ID'] === siteId);
  const ids = plans.map(p => p['利用者ID']);
  recs.forEach(r => { if (ids.indexOf(r['利用者ID']) < 0) ids.push(r['利用者ID']); }); // 予定外で記録がある人も出す
  const order = {}; plans.forEach(p => { order[p['利用者ID']] = Number(p['表示順']) || 999; });
  const vit = readTable_(SH.VIT).filter(v => v['測定日'] === date && v['削除'] !== 'TRUE');
  const siteName = {}; readSites_().forEach(s => { siteName[s.id] = s.name; });
  const acts = readTable_(SH.ACT).filter(x => x['日付'] === date && x['事業所ID'] === siteId);
  const signs = readTable_(SH.SIGN).filter(x => x['日付'] === date && x['事業所ID'] === siteId && x['取消'] === '');

  const list = ids.map(id => {
    const u = users.find(x => x.id === id);
    if (!u) return null;
    const r = recs.find(x => x['利用者ID'] === id) || {};
    return Object.assign({}, u, {
      planned: plans.some(p => p['利用者ID'] === id),
      arrive: r['来た時刻'] || '', arriveBy: r['来た記録方法'] || '', arriveWho: r['来た記録者'] || '',
      leave: r['帰った時刻'] || '', leaveBy: r['帰った記録方法'] || '', leaveWho: r['帰った記録者'] || '',
      vitals: vit.filter(v => v['利用者ID'] === id).map(v => vitalOut_(v, siteName))
        .sort((a, b) => a.time < b.time ? -1 : 1),
      activity: actOut_(acts.find(x => x['利用者ID'] === id)),
      signs: signs.filter(x => x['利用者ID'] === id).map(x => ({ id: x['確認ID'], signer: x['確認者'], at: x['登録日時'].slice(11, 16) })),
      order: order[id] || 999
    });
  }).filter(Boolean).sort((a, b) => a.order - b.order);

  return { date: date, weekday: wd, now: nowHM_(), today: today_(), site: site, users: list, me: me_() };
}

/**
 * 本人用：「きました」(mode='in') か「かえります」(mode='out') を選んで、自分を選んだとき
 * 結果 action: in / out（記録した）, already（もう記録がある）, notyet（来た記録がない）, early（帰りの受付前）
 */
function press(siteId, userId, mode) {
  return withLock_(() => {
    const date = today_(), t = nowHM_();
    const site = readSites_().find(s => s.id === siteId);
    if (!site) throw new Error('事業所が見つかりません');
    const u = findUser_(userId);
    const r = readTable_(SH.REC).find(x => x['日付'] === date && x['事業所ID'] === siteId && x['利用者ID'] === userId) || {};
    if (mode === 'in') {
      if (r['来た時刻']) return { action: 'already', time: r['来た時刻'] };
      upsertRec_(date, siteId, u, { '来た時刻': t, '来た記録方法': '本人', '来た記録者': me_() });
      log_('本人:きました', siteId, userId, t);
      return { action: 'in', time: t };
    }
    if (mode !== 'out') throw new Error('きました か かえります を えらんでね');
    if (r['帰った時刻']) return { action: 'already', time: r['帰った時刻'] };
    if (!r['来た時刻']) return { action: 'notyet' };
    if (site.returnFrom && minutes_(t) < minutes_(site.returnFrom)) return { action: 'early', returnFrom: site.returnFrom };
    upsertRec_(date, siteId, u, { '帰った時刻': t, '帰った記録方法': '本人', '帰った記録者': me_() });
    log_('本人:かえります', siteId, userId, t);
    return { action: 'out', time: t };
  });
}

/** 職員：今日の活動の記録（ごはん・かつどう・からだ・連絡帳の文）を保存する */
function saveActivity(siteId, userId, date, a) {
  a = a || {};
  const f = { 'ごはん': a.meal, 'かつどう': a.work, 'からだ': a.body, '連絡帳': a.note };
  Object.keys(f).forEach(k => { f[k] = String(f[k] || '').trim().slice(0, k === '連絡帳' ? 1000 : 40); });
  return withLock_(() => {
    date = date || today_();
    findUser_(userId);
    const sh = SpreadsheetApp.getActive().getSheetByName(SH.ACT);
    const h = HEAD['活動記録'];
    const cur = readTable_(SH.ACT).find(x => x['日付'] === date && x['事業所ID'] === siteId && x['利用者ID'] === userId);
    const row = [date, siteId, userId, f['ごはん'], f['かつどう'], f['からだ'], f['連絡帳'], me_(), stamp_()];
    sh.getRange(cur ? cur._row : sh.getLastRow() + 1, 1, 1, h.length).setValues([row]);
    log_('職員:活動記録', siteId, userId, date + ' ' + [f['ごはん'], f['かつどう'], f['からだ']].join('／'));
    return true;
  });
}

/** 本人の押しまちがいを取り消す（押してから2分以内・本人の記録だけ） */
function undoTap(siteId, userId, action) {
  return withLock_(() => {
    const date = today_();
    const r = readTable_(SH.REC).find(x => x['日付'] === date && x['事業所ID'] === siteId && x['利用者ID'] === userId);
    if (!r) return false;
    const age = (new Date() - parseStamp_(r['更新日時'])) / 1000;
    const k = action === 'in' ? '来た' : '帰った';
    if (r[k + '記録方法'] !== '本人' || age > UNDO_SEC) return false;
    const f = {}; f[k + '時刻'] = ''; f[k + '記録方法'] = ''; f[k + '記録者'] = '';
    upsertRec_(date, siteId, findUser_(userId), f);
    log_('本人:とりけし', siteId, userId, k + ' ' + r[k + '時刻'] + ' → 空');
    return true;
  });
}

/** 職員：時刻を入れる・直す・消す（hhmm が空なら消す） */
function staffSetTime(siteId, userId, date, mode, hhmm) {
  if (hhmm && !/^\d{1,2}:\d{2}$/.test(hhmm)) throw new Error('時刻の形が正しくありません');
  return withLock_(() => {
    date = date || today_();
    const k = mode === 'in' ? '来た' : '帰った';
    const r = readTable_(SH.REC).find(x => x['日付'] === date && x['事業所ID'] === siteId && x['利用者ID'] === userId);
    const before = r ? r[k + '時刻'] : '';
    const t = hhmm ? pad_(hhmm) : '';
    const f = {}; f[k + '時刻'] = t; f[k + '記録方法'] = t ? '職員' : ''; f[k + '記録者'] = t ? me_() : '';
    upsertRec_(date, siteId, findUser_(userId), f);
    log_('職員:' + k + '時刻', siteId, userId, date + ' ' + (before || '空') + ' → ' + (t || '空'));
    return { time: t };
  });
}

/** 職員：バイタルを1件追加（どの事業所からでも同じ表に入る） */
function addVital(siteId, userId, v) {
  const keys = ['temp', 'bpHigh', 'bpLow', 'pulse', 'spo2'];
  keys.forEach(k => { if (v[k] !== '' && v[k] != null && isNaN(Number(v[k]))) throw new Error('数字で入力してください'); });
  if (!keys.some(k => v[k] !== '' && v[k] != null) && !v.memo) throw new Error('値かメモを入れてください');
  return withLock_(() => {
    const u = findUser_(userId);
    const date = v.date || today_();
    const time = v.time ? pad_(v.time) : nowHM_();
    const id = Utilities.getUuid().slice(0, 8);
    const n = x => (x === '' || x == null) ? '' : String(Number(x));
    SpreadsheetApp.getActive().getSheetByName(SH.VIT).appendRow([
      id, date, time, userId, u.fullName, siteId, v.scene || '随時',
      n(v.temp), n(v.bpHigh), n(v.bpLow), n(v.pulse), n(v.spo2), v.memo || '', me_(), stamp_(), ''
    ]);
    log_('職員:バイタル追加', siteId, userId, [date, time, v.scene, v.temp, v.bpHigh + '/' + v.bpLow, v.pulse, v.spo2].join(' '));
    return { id: id };
  });
}

/** 職員：バイタルを取り消す（行は消さず「削除」に印をつける） */
function deleteVital(recordId) {
  return withLock_(() => {
    const row = readTable_(SH.VIT).find(v => v['記録ID'] === recordId);
    if (!row) throw new Error('記録が見つかりません');
    SpreadsheetApp.getActive().getSheetByName(SH.VIT).getRange(row._row, HEAD['バイタル'].indexOf('削除') + 1).setValue('TRUE');
    log_('職員:バイタル取消', row['事業所ID'], row['利用者ID'], recordId + ' ' + row['測定日'] + ' ' + row['測定時刻']);
    return true;
  });
}

/** 1人のバイタル履歴（全事業所・直近 days 日） */
function getVitalHistory(userId, days) {
  const from = Utilities.formatDate(new Date(Date.now() - (days || 7) * 86400000), TZ, 'yyyy-MM-dd');
  const siteName = {}; readSites_().forEach(s => { siteName[s.id] = s.name; });
  return readTable_(SH.VIT)
    .filter(v => v['利用者ID'] === userId && v['削除'] !== 'TRUE' && v['測定日'] >= from)
    .map(v => vitalOut_(v, siteName))
    .sort((a, b) => (b.date + b.time) < (a.date + a.time) ? -1 : 1);
}

/* ================= 帰りの確認（電子サイン） ================= */

/** 事業所の一覧（GitHub版が最初に読む） */
function getSites() { return readSites_(); }

/** サイン画面に出す中身。snapshot は「確認した内容」としてそのまま保存する文字列 */
function getSignView(siteId, userId, date) {
  const b = getBoard(siteId, date);
  const u = b.users.find(x => x.id === userId);
  if (!u) throw new Error('この日の記録に見つかりません');
  return { user: u, site: b.site, date: b.date, weekday: b.weekday, snapshot: snapshot_(b, u) };
}

/**
 * サインを保存する。s = { snapshot, image(dataURL png), signer, signerName, reason, device }
 * 画面に出した中身(snapshot)が今の記録と違えば保存しない（見ていない内容に確認がつくのを防ぐ）
 */
function saveSign(siteId, userId, date, s) {
  s = s || {};
  if (SIGNERS.indexOf(s.signer) < 0) throw new Error('確認した人を選んでください');
  if (s.signer === '家族' && !String(s.signerName || '').trim()) throw new Error('続柄（例：母）を入れてください');
  if (s.signer === '職員の代筆' && !String(s.reason || '').trim()) throw new Error('代筆の理由を選んでください');
  const m = String(s.image || '').match(/^data:image\/png;base64,([A-Za-z0-9+/=]+)$/);
  if (!m) throw new Error('サインの画像がありません');
  if (m[1].length > 1500000) throw new Error('サインの画像が大きすぎます');
  return withLock_(() => {
    const v = getSignView(siteId, userId, date);
    if (v.snapshot !== s.snapshot) throw new Error('記録が変わりました。画面を読み直してから、もう一度サインしてください');
    const id = Utilities.getUuid().slice(0, 8);
    const file = signFolder_().createFile(
      Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/png', v.date + '_' + siteId + '_' + userId + '_' + id + '.png'));
    const hash = sha256_(v.snapshot + '\n' + m[1]);
    SpreadsheetApp.getActive().getSheetByName(SH.SIGN).appendRow([
      id, v.date, siteId, userId, v.user.fullName, s.signer, String(s.signerName || '').slice(0, 30), String(s.reason || '').slice(0, 100),
      v.snapshot, file.getId(), hash, String(s.device || '').slice(0, 200), me_(), stamp_(), ''
    ]);
    log_('確認:サイン', siteId, userId, v.date + ' ' + s.signer + ' ' + id);
    return { id: id, hash: hash };
  });
}

/** 確認記録1件と画像を返し、ハッシュを計算しなおして改ざんがないか確かめる */
function getSign(signId) {
  const r = readTable_(SH.SIGN).find(x => x['確認ID'] === signId);
  if (!r) throw new Error('確認記録が見つかりません');
  const b64 = Utilities.base64Encode(DriveApp.getFileById(r['サイン画像ID']).getBlob().getBytes());
  const now = sha256_(r['確認内容'] + '\n' + b64);
  return { id: signId, date: r['日付'], signer: r['確認者'], signerName: r['確認者名・続柄'], reason: r['代筆理由'],
           snapshot: r['確認内容'], image: 'data:image/png;base64,' + b64, hash: r['ハッシュ(SHA-256)'], hashNow: now,
           intact: now === r['ハッシュ(SHA-256)'], device: r['端末'], who: r['記録者'], at: r['登録日時'], canceled: r['取消'] };
}

/** 取り消し（行は消さない。訂正は取り消し＋新しいサインで行う） */
function cancelSign(signId, reason) {
  if (!String(reason || '').trim()) throw new Error('取り消す理由を入れてください');
  return withLock_(() => {
    const r = readTable_(SH.SIGN).find(x => x['確認ID'] === signId);
    if (!r) throw new Error('確認記録が見つかりません');
    SpreadsheetApp.getActive().getSheetByName(SH.SIGN).getRange(r._row, HEAD['確認記録'].indexOf('取消') + 1)
      .setValue(stamp_() + ' ' + String(reason).slice(0, 100));
    log_('確認:取消', r['事業所ID'], r['利用者ID'], signId + ' ' + reason);
    return true;
  });
}

/* ================= GitHub版から呼ぶ入口 ================= */

const API_ = { getSites, getBoard, press, undoTap, saveActivity, staffSetTime, addVital, deleteVital, getVitalHistory, getSignView, saveSign, getSign, cancelSign };

/**
 * POST {key, who, fn, args} → {ok, result | error}
 * スクリプトプロパティ API_KEY と合わないものは受けつけない
 */
function doPost(e) {
  let out;
  try {
    const body = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || body.key !== key) throw new Error('合言葉（APIキー）が違います');
    if (!Object.prototype.hasOwnProperty.call(API_, body.fn)) throw new Error('使えない操作です: ' + body.fn);
    CALLER_ = String(body.who || '名前なし').slice(0, 40) + '（GitHub版）';
    out = { ok: true, result: API_[body.fn].apply(null, body.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= 内部処理 ================= */

/** 画面に表示した記録の中身（この文字列そのものを保存・ハッシュする） */
function snapshot_(b, u) {
  return JSON.stringify({
    日付: b.date, 事業所: b.site.name, 利用者ID: u.id, 氏名: u.fullName,
    来た: u.arrive, 帰った: u.leave,
    ごはん: u.activity.meal, かつどう: u.activity.work, からだ: u.activity.body, 連絡帳: u.activity.note,
    バイタル: u.vitals.map(v => [v.scene, v.time, v.site, v.temp && v.temp + '℃', v.bpHigh && v.bpHigh + '/' + v.bpLow,
      v.pulse && '脈' + v.pulse, v.spo2 && 'SpO2 ' + v.spo2, v.memo].filter(Boolean).join(' '))
  });
}

function sha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

/** サイン画像の保存先フォルダ。スクリプトプロパティ SIGN_FOLDER_ID がなければ作る */
function signFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SIGN_FOLDER_ID');
  if (id) return DriveApp.getFolderById(id);
  const f = DriveApp.createFolder('利用記録_サイン画像（サンプル）');
  props.setProperty('SIGN_FOLDER_ID', f.getId());
  return f;
}

function readTable_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  const v = sh.getDataRange().getDisplayValues();
  const h = v[0];
  return v.slice(1).map((r, i) => {
    const o = { _row: i + 2 };
    h.forEach((k, j) => { o[k] = r[j]; });
    return o;
  }).filter(o => o[h[0]] !== '');
}

function readSites_() {
  return readTable_(SH.SITE).filter(s => String(s['有効']).toUpperCase() === 'TRUE')
    .map(s => ({ id: s['事業所ID'], name: s['事業所名'], type: s['種別'],
                 start: s['提供開始'], end: s['提供終了'], returnFrom: s['帰り受付開始'] }));
}

function readUsers_() {
  return readTable_(SH.USER).filter(u => String(u['有効']).toUpperCase() === 'TRUE')
    .map(u => ({ id: u['利用者ID'], fullName: u['氏名'], name: u['表示名（ひらがな）'], mark: u['マーク'] || '●',
                 color: u['色'] || '#1E5AA8', photo: u['写真ファイルID'] || '' }));
}

function findUser_(id) {
  const u = readUsers_().find(x => x.id === String(id));
  if (!u) throw new Error('利用者が見つかりません: ' + id);
  return u;
}

function actOut_(a) {
  a = a || {};
  return { meal: a['ごはん'] || '', work: a['かつどう'] || '', body: a['からだ'] || '', note: a['連絡帳'] || '' };
}

function vitalOut_(v, siteName) {
  return { id: v['記録ID'], date: v['測定日'], time: v['測定時刻'], site: siteName[v['事業所ID']] || v['事業所ID'],
           scene: v['場面'], temp: v['体温'], bpHigh: v['血圧(上)'], bpLow: v['血圧(下)'],
           pulse: v['脈拍'], spo2: v['SpO2'], memo: v['メモ'], who: v['記録者'] };
}

function upsertRec_(date, siteId, u, fields) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.REC);
  const h = HEAD['利用記録'];
  const cur = readTable_(SH.REC).find(x => x['日付'] === date && x['事業所ID'] === siteId && x['利用者ID'] === u.id);
  const row = cur ? h.map(k => cur[k]) : [date, siteId, u.id, u.fullName, '', '', '', '', '', '', ''];
  Object.keys(fields).forEach(k => { row[h.indexOf(k)] = fields[k]; });
  row[h.indexOf('更新日時')] = stamp_();
  const at = cur ? cur._row : sh.getLastRow() + 1;
  sh.getRange(at, 1, 1, h.length).setValues([row]);
}

function log_(action, siteId, userId, detail) {
  SpreadsheetApp.getActive().getSheetByName(SH.LOG).appendRow([stamp_(), action, siteId, userId, detail, me_()]);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('混み合っています。もう一度おしてください');
  try { return fn(); } finally { lock.releaseLock(); }
}

function me_() { try { return Session.getActiveUser().getEmail() || CALLER_; } catch (e) { return CALLER_; } }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function nowHM_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm'); }
function stamp_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function parseStamp_(s) { const m = String(s).match(/(\d+)-(\d+)-(\d+) (\d+):(\d+):(\d+)/); return m ? new Date(m[1] + '-' + m[2] + '-' + m[3] + 'T' + m[4] + ':' + m[5] + ':' + m[6] + '+09:00') : new Date(0); }
function weekdayOf_(date) { const p = date.split('-').map(Number); return '日月火水木金土'[new Date(p[0], p[1] - 1, p[2]).getDay()]; }
function minutes_(hm) { const p = String(hm).split(':'); return Number(p[0]) * 60 + Number(p[1]); }
function pad_(hm) { const p = hm.split(':'); return ('0' + p[0]).slice(-2) + ':' + p[1]; }
