/**
 * 「日報」スペースの投稿を「顧客ごとの1行」に分解して、スプレッドシート「日報データ（自動更新）」にためる。
 *
 *   【日報】12月2日(水)| 松浦
 *   ■1. 外勤・商談進捗(…)        → 区分「外勤・商談」
 *   福山大学(田中様):ポスター受領  → 顧客「福山大学」、先方担当「田中様」、内容「ポスター受領」
 *   ■2. 進行・事務(…)            → 区分「進行・事務」
 *   ■3. 共有・相談(…)            → 区分「共有・相談」
 *   ■4.明日の主な予定             → 区分「明日の予定」
 *
 * 「顧客：内容」の形でない行は、直前の行の続きとしてつなげる。
 * collect() の最後に毎回呼ばれる。最初の回収や作り直しは collectNippo() を手で実行する。
 */

const NIPPO_LOG_NAME = '日報データ（自動更新）';
const NIPPO_HEADER = ['日付', '担当', '区分', '顧客', '顧客キー', '先方担当', '内容', '投稿ID'];
const NIPPO_SECTIONS = ['外勤・商談', '進行・事務', '共有・相談', '明日の予定'];
const NIPPO_ALIAS_HEADER = ['顧客キー（自動）', 'まとめる名前（手で入力）', '種別（自動）', '種別（手で直す）'];
const NIPPO_ALIAS_NOTE = '「まとめる名前」に入れると表記ゆれをまとめて表示します。「種別（手で直す）」に「顧客」「見込み客」「取引先」「社内・その他」を入れると自動判定より優先します。空欄ならそのまま。';
const CLIENT_TYPES = ['顧客', '見込み客', '要確認', '取引先', '社内・その他'];

/** 手で実行する用：日報を回収する（時間切れなら、もう一度実行すると続きから） */
function collectNippo() {
  const n = collectNippo_(Date.now());
  Logger.log('日報：%s件の投稿から%s行を追加しました%s', n.messages, n.rows, n.done ? '（完了）' : '（時間切れ。もう一度実行してください）');
}

/** 日報を最初から作り直す（日報データの行を消して回収し直す） */
function resetNippo() {
  const sheet = getNippoLog_();
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, NIPPO_HEADER.length).clearContent();
  PropertiesService.getScriptProperties().deleteProperty('NIPPO_LAST_TIME');
  Logger.log('日報データを空にしました。collectNippo を実行してください');
}

function collectNippo_(startedAt) {
  const props = PropertiesService.getScriptProperties();
  let lastTime = props.getProperty('NIPPO_LAST_TIME');
  const filter = lastTime ? `createTime > "${lastTime}"` : '';
  const rows = [];
  let messages = 0;
  let done = true;
  let pageToken;

  outer:
  do {
    const opts = { pageSize: 100, orderBy: 'createTime ASC' };
    if (filter) opts.filter = filter;
    if (pageToken) opts.pageToken = pageToken;
    const res = Chat.Spaces.Messages.list(NIPPO_SPACE_NAME, opts);
    for (const msg of res.messages || []) {
      if (Date.now() - startedAt > CONFIG.MAX_RUNTIME_MS) { done = false; break outer; }
      const sender = msg.sender && msg.sender.displayName ? msg.sender.displayName : '';
      parseNippo_(msg.text || '', new Date(msg.createTime), sender)
        .forEach((r) => rows.push(r.concat([msg.name.split('/').pop()])));
      lastTime = msg.createTime;
      messages++;
    }
    pageToken = res.nextPageToken;
  } while (pageToken);

  if (rows.length) {
    const sheet = getNippoLog_();
    const safe = (v) => (typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v);
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, NIPPO_HEADER.length)
      .setValues(rows.map((r) => r.map(safe)));
  }
  if (lastTime) props.setProperty('NIPPO_LAST_TIME', lastTime);
  return { messages: messages, rows: rows.length, done: done };
}

/**
 * 日報1件を分解する。戻り値: [[日付, 担当, 区分, 顧客, 顧客キー, 先方担当, 内容], ...]
 * 日報の形式でない投稿は空配列。
 */
function parseNippo_(raw, created, senderName) {
  const text = raw.normalize('NFKC').replace(/\r/g, '');
  const lines = text.split('\n');
  const head = lines[0] || '';
  if (!/日報/.test(head) && !/^\s*■\s*1/m.test(text)) return [];

  // 日付：見出しの「12月2日」。年は投稿日から（12月の日報を1月に出したときは前年）
  let date = Utilities.formatDate(created, CONFIG.TZ, 'yyyy-MM-dd');
  const md = head.match(/(\d{1,2})月(\d{1,2})日/);
  if (md) {
    let y = Number(Utilities.formatDate(created, CONFIG.TZ, 'yyyy'));
    const cm = Number(Utilities.formatDate(created, CONFIG.TZ, 'M'));
    if (Number(md[1]) - cm > 6) y--;
    date = `${y}-${('0' + md[1]).slice(-2)}-${('0' + md[2]).slice(-2)}`;
  }
  // 担当：見出しの「| 松浦」「担当:廣中 隆宏」、なければ投稿者の名前
  const who = (head.match(/(?:\||担当\s*[:：])\s*([^|]+?)\s*$/) || [])[1] || '';
  const person = (senderName && senderName !== 'Deleted User' ? senderName : who || senderName || '不明').replace(/\s+/g, '');

  const rows = [];
  let section = '';
  let last = null;
  const body = lines.slice(1).map((l) => l.trim()).filter((l) => l);
  const BULLET = /^[・\-\*●○◆]\s*/;
  const FIELD = /^(担当|内容|結果|日時|場所|目的|件名|備考|次回|対応|進捗)$/;
  const newRow = (client, contact, content) => {
    last = [date, person, section, client, client ? clientKey_(client) : '', contact, content];
    rows.push(last);
  };
  const append = (text) => { last[6] = last[6] ? last[6] + ' ' + text : text; };

  body.forEach((line, i) => {
    const sec = line.match(/^■\s*(\d)/);
    if (sec || /^■/.test(line)) {
      const idx = sec ? Number(sec[1]) - 1
        : /外勤|商談/.test(line) ? 0 : /進行|事務/.test(line) ? 1 : /共有|相談/.test(line) ? 2 : /予定/.test(line) ? 3 : -1;
      section = NIPPO_SECTIONS[idx] || line.replace(/^■\s*/, '').slice(0, 10);
      last = null;
      return;
    }
    if (!section) return; // 見出しより前の行（「午前お休みをいただきました」など）は飛ばす
    if (!line.replace(/[・\-\*●○◆\s.。、]/g, '')) return; // 「・」だけの行
    const next = body[i + 1] || '';

    // 「顧客：内容」。「14:00」のような時刻のコロンは区切りに使わない
    const m = line.match(/^(?:[・\-\*●○◆]\s*)?([^:：]{1,40}?)\s*[:：](?!\d{2})\s*(.*)$/);
    const name = m ? m[1].trim() : '';

    // 「担当:」「内容:」「結果:」は、直前の顧客の項目（廣中さんの以前の書き方）
    if (m && FIELD.test(name)) {
      if (!last) newRow('', '', '');
      if (name === '担当' && !last[5]) last[5] = m[2].trim();
      append(name + ':' + m[2].trim());
      return;
    }
    // 「件名: 詳細」のように、コロンの後に空白がある長い行は、前の顧客の続き（廣中さんの書き方）
    const subLine = last && /^[^:]{1,40}: /.test(line) && name.length > 12;
    if (m && !subLine && !/^https?$/i.test(name) && !/^[\d\s~〜\-]+$/.test(name)) {
      const contact = (name.match(/[(（]([^)）]*)[)）]/) || [])[1] || '';
      newRow(name.replace(/[(（][^)）]*[)）]/g, '').trim(), contact, m[2].trim());
      return;
    }
    // 顧客名だけの短い行の下に「・」や「担当:」が続く書き方（奥山さん・廣中さんの以前の書き方）
    if (!m && line.length <= 30 && !BULLET.test(line) && !/[。、!！?？]/.test(line) &&
        (BULLET.test(next) || /^(担当|内容|結果)\s*[:：]/.test(next))) {
      newRow(line.replace(/[(（][^)）]*[)）]/g, '').trim(), (line.match(/[(（]([^)）]*)[)）]/) || [])[1] || '', '');
      return;
    }
    // 「・顧客 先方様/内容」の書き方（岡本さんの以前の書き方）
    // 「1/10納品予定」のような日付の「/」は区切りに使わない
    const slash = line.match(/^[・\-\*●○◆]\s*([^\/／]{1,30}?)[\/／](?!\d)\s*(.*)$/);
    if (slash && !(last && last[3] && !last[6])) {
      const head2 = slash[1].trim().split(/\s+/);
      newRow(head2[0], head2.slice(1).join(' '), slash[2].trim());
      return;
    }
    if (last) { append(line); return; } // 前の行の続き
    if (!/^(なし|特になし|外勤なし|本日外勤無し|本日外勤なし)$/.test(line)) newRow('', '', line); // 顧客名のない行
  });
  return rows.filter((r) => r[3] || r[6].replace(/[・\-\*\s]/g, ''));
}

/** 同じ会社を1つにまとめるための名前（「株式会社」や部署名を外す） */
function clientKey_(name) {
  return name.normalize('NFKC')
    .replace(/株式会社|\(株\)|有限会社|\(有\)|合同会社|様$/g, '')
    .trim()
    .split(/\s+/)[0];
}

/** 日報データのスプレッドシートを開く（なければ保存先フォルダに作る） */
function getNippoLog_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('NIPPO_LOG_ID');
  if (id) {
    try {
      if (!DriveApp.getFileById(id).isTrashed()) return SpreadsheetApp.openById(id).getSheetByName('日報明細');
    } catch (e) { /* 削除されていたら作り直す */ }
  }
  const ss = SpreadsheetApp.create(NIPPO_LOG_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID));
  const sheet = ss.getSheets()[0];
  sheet.setName('日報明細');
  sheet.getRange(1, 1, 1, NIPPO_HEADER.length).setValues([NIPPO_HEADER]).setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(4, 200);
  sheet.setColumnWidth(7, 520);
  const alias = ss.insertSheet('名寄せ');
  alias.getRange(1, 1, 1, NIPPO_ALIAS_HEADER.length).setValues([NIPPO_ALIAS_HEADER]).setFontWeight('bold');
  alias.getRange(1, 6).setValue(NIPPO_ALIAS_NOTE);
  alias.setColumnWidth(1, 220);
  alias.setColumnWidth(2, 220);
  props.setProperty('NIPPO_LOG_ID', ss.getId());
  return sheet;
}

// ---- 顧客かどうかの判定 ----

// 会社・団体・お店を表す言葉
const CLIENT_PATTERN = new RegExp([
  '株式会社', '有限会社', '合同会社', '\\(株\\)', '病院', '医院', 'クリニック', '歯科', '眼科', '内科', '外科', '皮膚科', '皮ふ科',
  '小児科', '耳鼻', '整形', '産婦人科', '薬局', '動物病院', '学校', '大学', '短大', '高校', '高等学校', '中学', '小学', '小$',
  '幼稚園', '保育園', 'こども園', '塾', '学院', '学園', '教室', 'スクール', 'アカデミー', '協会', '組合', '連合会', '商店街',
  '会議所', '法人', '財団', '事務所', '市$', '市役所', '町$', '村$', '県', '役場', '課$', '局$', '署$', '銀行', '信用金庫', '信金',
  'JA', '農協', 'ホテル', '旅館', '館$', '店$', '堂$', '屋$', '亭$', '社$', '工業', '産業', '商事', '商会', '物流', '運輸', '海運',
  '建設', '工務店', '不動産', '住宅', '電機', '電気', '印刷', '製作所', '精工', '食品', '製菓', '自動車', 'モータース', 'タクシー',
  'バス$', '寺$', '神社', '大社', 'ライオンズ', 'ロータリー', 'クラブ', 'センター', 'ジム', 'GYM', '美術館', '博物館', '企画',
  '工房', '設備', '石材', '牧場', 'ファーム', '会$', '支店', '本社', '営業所', '研究所', '機構', 'グループ', 'ホールディングス',
].join('|'));

// 社内の作業・日付・記号など、顧客ではないもの
const NOT_CLIENT_PATTERN = new RegExp([
  '^[*＊>＞@＠#【\\[〇○●・\\-]', '【', 'さん$', '^\\d', '月末', '月中', '月上旬', '月下旬', '期限', '年度', '今週', '来週', '本日',
  '明日', '午前', '午後', '休暇', '休み', '有給', 'Claude', 'GWS', 'Google', 'Gemini', 'DX', '補助金', '勉強会', '研修', '会議',
  'ミーティング', '資料', 'まとめ', '入稿', '作成', '管理', '関連', '社内', '外勤', '事務', '予定', '業務', '整理', 'リサーチ',
  '調査', '開拓', '新規', 'アタック', '年賀状', '見積', '請求', '経理', '清掃', '掃除', '日報', '報告', '連絡', '共有', '相談',
  '確認', '対応', '案件', 'に関', 'の流れ', '移行', '在庫', '活用', 'データ', 'インスタ', 'SNS', '投稿', 'LLMO', 'SEO', '広告運用', '採用支援', 'について',
  '^DS$', '^JR$', '駅$', '^担当$', '^内容$', '^結果$', '^その他$', '^なし$', '^他$',
].join('|'));

// 顧客・見込み客・取引先の名簿（スプレッドシートのタブ）
//   gid: URLの「gid=」の数字、または name: タブ名。header: 読む列の見出し（省略すると会社名らしい列を自動で探す）
const MASTER_SOURCES = [
  // 【02_52期_案件管理】
  { ss: '1Sb7R0Ms2FCnUA9nVQj13mUzW4DwPlIdTnEmiok7120E', gid: 0, type: '顧客' },
  { ss: '1Sb7R0Ms2FCnUA9nVQj13mUzW4DwPlIdTnEmiok7120E', gid: 672735237, type: '取引先' },
  // 【01_52期_売上実績管理表】
  { ss: '1mTO0zKQqVIBXQj6NU3Onl9XisDeh4yxd_3jbz9sLyoM', gid: 1137523268, type: '見込み客', header: '会社名' },
  { ss: '1mTO0zKQqVIBXQj6NU3Onl9XisDeh4yxd_3jbz9sLyoM', name: '■元データ（自動取込）', type: '顧客', header: '顧客名' },
  { ss: '1mTO0zKQqVIBXQj6NU3Onl9XisDeh4yxd_3jbz9sLyoM', name: '■元データ（自動取込）', type: '取引先', header: '仕入先' },
];
const MASTER_HEADER_PATTERN = /(顧客|仕入|取引先|得意先|会社|企業|社名|法人|名称|屋号|団体)/;
const MASTER_SKIP = /^(社内|営業実績|なし|未定|-|－|ー)$/;
// 同じ名前が複数の名簿にあるときの優先順
const MASTER_PRIORITY = ['顧客', '見込み客', '取引先'];

/** タブの中から会社名の列を探して、名前の一覧を返す */
function readMasterNames_(sheet, header) {
  const values = sheet.getDataRange().getDisplayValues();
  if (!values.length) return { names: [], column: '' };
  // 見出し行：先頭10行のうち、指定の見出し（なければ会社名らしい見出し）がある最初の行
  let headRow = -1, col = -1;
  for (let r = 0; r < Math.min(10, values.length) && col < 0; r++) {
    const cells = values[r].map((v) => String(v).trim());
    let c;
    if (header) {
      c = cells.indexOf(header);
    } else {
      c = cells.findIndex((v) => MASTER_HEADER_PATTERN.test(v) && /名/.test(v) && v.length <= 12);
      if (c < 0) c = cells.findIndex((v) => MASTER_HEADER_PATTERN.test(v) && v.length <= 12);
    }
    if (c >= 0) { headRow = r; col = c; }
  }
  if (col < 0) {
    if (header) return { names: [], column: `「${header}」が見つかりません` };
    // 見つからなければ、文字の入ったセルが一番多い列
    const score = values[0].map((_, c) => values.filter((row) => /\D{2,}/.test(String(row[c]))).length);
    col = score.indexOf(Math.max.apply(null, score));
  }
  const seen = {};
  const names = [];
  values.slice(headRow + 1).forEach((row) => {
    const v = String(row[col] || '').trim();
    if (v.length < 2 || /^\d+$/.test(v) || MASTER_SKIP.test(v) || seen[v]) return;
    seen[v] = true;
    names.push(v);
  });
  return { names: names, column: headRow >= 0 ? values[headRow][col] : `${col + 1}列目` };
}

/** 名簿の設定1件に対応するタブを開く */
function openMasterSheet_(src, books) {
  if (!books[src.ss]) books[src.ss] = SpreadsheetApp.openById(src.ss);
  const ss = books[src.ss];
  return src.name ? ss.getSheetByName(src.name) : ss.getSheets().find((s) => s.getSheetId() === src.gid);
}

/** 顧客・見込み客・取引先の名簿（6時間キャッシュ）：[{ type, full, key }] */
function getMasterList_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('MASTER_LIST');
  if (hit) return JSON.parse(hit);
  const list = [];
  const books = {};
  MASTER_SOURCES.forEach((src) => {
    try {
      const sheet = openMasterSheet_(src, books);
      if (!sheet) return;
      readMasterNames_(sheet, src.header).names.forEach((n) => {
        const full = n.normalize('NFKC').replace(/\s+/g, '');
        list.push({ type: src.type, full: full, key: clientKey_(n) });
      });
    } catch (e) {
      Logger.log('名簿を読めませんでした（%s）: %s', src.name || src.gid, e.message);
    }
  });
  try { cache.put('MASTER_LIST', JSON.stringify(list), 6 * 60 * 60); } catch (e) { /* 大きすぎるときは毎回読む */ }
  return list;
}

/** 名簿に載っていればその種別（MASTER_PRIORITY の順で優先）、なければ空文字 */
function lookupMaster_(key, list) {
  const k = String(key).normalize('NFKC').replace(/\s+/g, '');
  if (k.length < 2) return '';
  let found = '';
  list.forEach((m) => {
    const hit = m.key === key || m.full === k ||
      (k.length >= 3 && m.full.indexOf(k) >= 0) || (m.key.length >= 3 && k.indexOf(m.key) >= 0);
    if (hit && (!found || MASTER_PRIORITY.indexOf(m.type) < MASTER_PRIORITY.indexOf(found))) found = m.type;
  });
  return found;
}

/** 顧客キーの種別を自動で判定する：'顧客' | '見込み客' | '取引先' | '社内・その他' | '要確認' */
function classifyClient_(key, master) {
  const k = String(key).normalize('NFKC').trim();
  if (!k || k.length <= 1) return '社内・その他';
  const m = master ? lookupMaster_(k, master) : '';
  if (m) return m;
  if (NOT_CLIENT_PATTERN.test(k) && !/(株式会社|病院|医院|クリニック|大学|学校|協会|組合|事務所|[店屋亭]$)/.test(k)) return '社内・その他';
  if (CLIENT_PATTERN.test(k)) return '顧客';
  if (k.length > 20 || /[。、を]/.test(k)) return '社内・その他';
  return '要確認';
}

/**
 * 名寄せシートを最新にする：見出しを今の形にそろえ、まだない顧客キーを足し、「種別（自動）」を入れ直す。
 * 戻り値: { alias: {キー: まとめる名前}, types: {キー: 種別} }
 */
function refreshAliasSheet_(ss, keys) {
  let sheet = ss.getSheetByName('名寄せ');
  if (!sheet) sheet = ss.insertSheet('名寄せ');
  if (sheet.getRange(1, 3).getValue() !== NIPPO_ALIAS_HEADER[2]) {
    sheet.getRange(1, 1, 1, 6).clearContent();
    sheet.getRange(1, 1, 1, NIPPO_ALIAS_HEADER.length).setValues([NIPPO_ALIAS_HEADER]).setFontWeight('bold');
    sheet.getRange(1, 6).setValue(NIPPO_ALIAS_NOTE);
    sheet.setColumnWidth(3, 110);
    sheet.setColumnWidth(4, 140);
    sheet.setFrozenRows(1);
  }
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['顧客', '見込み客', '取引先', '社内・その他'], true)
    .setAllowInvalid(true).build();
  sheet.getRange('D2:D').setDataValidation(rule);
  const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues() : [];
  const listed = {};
  rows.forEach((r) => { listed[r[0]] = true; });
  Object.keys(keys).filter((k) => !listed[k]).sort().forEach((k) => rows.push([k, '', '', '']));

  const alias = {}, types = {};
  const master = getMasterList_();
  rows.forEach((r) => {
    r[2] = classifyClient_(r[0], master);
    if (r[1]) alias[String(r[0])] = String(r[1]);
    types[String(r[0])] = CLIENT_TYPES.indexOf(String(r[3])) >= 0 ? String(r[3]) : r[2];
  });
  if (rows.length) sheet.getRange(2, 1, rows.length, 4).setValues(rows);
  return { alias: alias, types: types, sheet: sheet };
}

/**
 * 確認用：顧客キーと件数・判定結果を、テキストファイル「顧客判定チェック.txt」に書き出す。
 * Claude にドライブ経由で読んでもらい、「要確認」を判定してもらうための材料。
 */
function exportClientKeys() {
  CacheService.getScriptCache().remove('MASTER_LIST'); // 名簿を読み直す
  const sheet = getNippoLog_();
  const counts = {};
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 5, sheet.getLastRow() - 1, 1).getValues().forEach((r) => {
      if (r[0]) counts[r[0]] = (counts[r[0]] || 0) + 1;
    });
  }
  const info = refreshAliasSheet_(sheet.getParent(), counts);
  const order = CLIENT_TYPES.concat(['']);
  const keys = Object.keys(info.types).sort((a, b) =>
    order.indexOf(info.types[a]) - order.indexOf(info.types[b]) || (counts[b] || 0) - (counts[a] || 0));
  const total = {};
  keys.forEach((k) => { total[info.types[k]] = (total[info.types[k]] || 0) + 1; });
  // どの列を名簿として読んだか（確認用）
  let masterInfo = '';
  const books = {};
  MASTER_SOURCES.forEach((src) => {
    try {
      const s = openMasterSheet_(src, books);
      if (!s) { masterInfo += `${src.type}: タブが見つかりません (${src.name || 'gid=' + src.gid})\n`; return; }
      const r = readMasterNames_(s, src.header);
      masterInfo += `${src.type}: 「${books[src.ss].getName()}」のタブ「${s.getName()}」の列「${r.column}」 ${r.names.length}件 例: ${r.names.slice(0, 15).join(' / ')}\n`;
      masterInfo += `  先頭3行: ${JSON.stringify(s.getRange(1, 1, Math.min(3, s.getLastRow() || 1), Math.min(15, s.getLastColumn() || 1)).getDisplayValues())}\n`;
    } catch (e) { masterInfo += `${src.type}: 読めませんでした（${e.message}）\n`; }
  });
  const text = masterInfo + '件数: ' + JSON.stringify(total) + '\n種別\t件数\t顧客キー\n' +
    keys.map((k) => `${info.types[k]}\t${counts[k] || 0}\t${k}`).join('\n');

  const root = DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);
  const old = findLive_(root.getFilesByName('顧客判定チェック.txt'));
  if (old) old.setContent(text); else root.createFile('顧客判定チェック.txt', text, MimeType.PLAIN_TEXT);
  Logger.log('顧客判定チェック.txt を書き出しました: %s', JSON.stringify(total));
}

/** ポータル用：顧客カルテのデータ */
function getNippoData() {
  const sheet = getNippoLog_();
  const ss = sheet.getParent();
  const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues() : [];
  const keys = {};
  rows.forEach((r) => { if (r[4]) keys[r[4]] = true; });
  const info = refreshAliasSheet_(ss, keys);

  const entries = [];
  const types = {};
  rows.forEach((r) => {
    if (!r[4]) return; // 顧客名のない行はカルテに出さない
    const key = info.alias[r[4]] || String(r[4]);
    // まとめた先の種別は、まとめる前のどれかが「顧客」ならその種別を優先
    const t = info.types[r[4]] || '要確認';
    if (!types[key] || CLIENT_TYPES.indexOf(t) < CLIENT_TYPES.indexOf(types[key])) types[key] = t;
    const date = r[0] instanceof Date ? Utilities.formatDate(r[0], CONFIG.TZ, 'yyyy-MM-dd') : String(r[0]);
    entries.push([date, String(r[1]), String(r[2]), key, String(r[3]), String(r[5]), String(r[6]).slice(0, 600)]);
  });
  return { entries: entries, types: types, url: ss.getUrl() };
}
