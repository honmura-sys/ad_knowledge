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
// 顧客区分（取引の有無と始まった時期）
const STAGES = ['既存顧客', '新規顧客', '見込み客'];
// 日報で「取引があった」とみなす言葉
const DEAL_WORDS = /(受注|成約|契約(締結|成立|完了|更新|継続|いただ|を?いただ)|ご契約|申込(書)?.{0,8}(受領|いただ|回収|頂)|発注(を)?(いただ|頂|受け)|正式(に)?(依頼|発注|決定|受注)|納品(完了|済|しました|した|予定)?|校了|入金|請求書(発行|送付|提出)|継続(決定|確定|受注|いただ|頂|掲出)|更新(決定|確定)|掲出(開始|中))/;
// 同じ行にあれば取引とはみなさない言葉
const NO_DEAL_WORDS = /(失注|見送|不採用|断られ|ムリ|無理|保留|検討中|できず|ならず|難しい|未定|かどうか|予定なし)/;
// 日報で「新規の取引」とみなす言葉
const NEW_DEAL_WORDS = /(新規(受注|契約|成約|取引|獲得|顧客|案件獲得)|初(受注|取引|契約|発注|案件)|初めての(ご)?(依頼|発注|取引|ご依頼))/;
// 継続中の契約（電柱看板・JR看板などは案件管理に載らず、日報にだけ「継続」と出てくる）。あれば既存顧客
const CONTINUE_WORDS = /(継続|契約更新|更新(手続|契約|時期|案内|確認|の確認)|据え?置き|掲出中|契約中|次年度|年間契約)/;
// 同じ行にあれば継続とはみなさない言葉
const NO_CONTINUE_WORDS = /(解約|撤去|打ち?切|継続(しない|なし|されない|せず|不可|見送|ならず|は難し))/;
// 取引の始まりがこの日数以内なら「新規顧客」
const NEW_CLIENT_DAYS = 365;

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

// 名簿の名前に続いていたら、その名前の日報とみなす言葉（例：「扶桑物流への再アプローチ」→ 扶桑物流）
const AFTER_NAME = /^(の|への|へ|に|と|・|、|,|\/|提案|案件|見積|施工|申請|継続|件|DS|電柱|看板|ポロシャツ|封筒|診察券|チラシ|ポスティング|媒体|清掃|折込|納品|引取|引き取り|来社|交渉|対応|中止|進行|完了)/;
// 役所・学校などは、仕入先の名簿に同じ名前があっても取引先にしない（市に許可料を払う、など）
const PUBLIC_BODY = /(市|町|村|県|役所|課|局|委員会|協議会|学校|小学|中学|高校|大学|PTA|教育)/;

// 表記ゆれ・作業名つきの名前を、顧客名にそろえる（Claude が日報を見て作成。名寄せシートの「まとめる名前」より先に効く）
const CANON_FIX = {
  'ひまわり工業': ['鉄板焼'],
  '鉄板焼伊万里': ['伊万里'],
  '尾道市農林水産課': ['農林水産課', '尾道市役所農林水産課'],
  'コロナワールド': ['月曜日のコロナワールド', 'コロナワールド福山'],
  '米田耳鼻咽喉科': ['米田耳登鼻咽喉科'],
  '後藤鉱泉所': ['後藤後藤鉱泉所'],
  '尾道市選挙管理委員会': ['尾道市選管'],
  'すみはら塾': ['すみはら塾チラシ納品完了、折込2', 'すみはら塾ポスティングチラシ納品', 'すみはら塾チラシ1'],
  'ぎおん皮膚科': ['ぎおん皮膚科封筒納品', 'ぎおん皮膚科封筒引き取り'],
  '岩城島診療所': ['岩城島診療所の診察券納品'],
  'ひがき眼科': ['府中駅ひがき眼科媒体'],
  'ひらはら会': ['ひらはら会パンフレット校了、1', 'ひらはら会パンフレット制作完了、1'],
  '中央交通': ['中央交通ポケット時刻表'],
  'さくらしまなみホテル': ['さくらしまなみホテルランドリーリスト1'],
  '弘田内科クリニック': ['弘田内科クリニック診察券'],
  '尾道本通り商店街': ['尾道駅商店街駅舎展示', '尾道商店街駅舎展示', '尾道本通り商店街連合会'],
  '尾道ライオンズクラブ': ['尾道ライオンズ'],
  'ロイヤルドライビングスクール': ['ロイヤル'],
  'みやけ歯科医院': ['みやけ歯科'],
  'もだ内科クリニック': ['もだ内科'],
  'えみこども歯科クリニック': ['えみこども歯科'],
  '東京海上日動火災保険': ['東京海上日動'],
  'アリアンスセキュリティー': ['アリアンスセキュリティ', 'セキュ'],
  'うみとうみ': ['うみとうみへ'],
  '高須小学校': ['高須小'],
  '村上隆一': ['村上りゅういち', '村上'],
  'おかやま山陽高校': ['おかやま山陽'],
  'カープランニング': ['カープランニング広島'],
  'あいみんペットメモリアル': ['あいみん'],
  '新倉敷メディカルスクエア': ['倉敷メディカルスクエア'],
  '中華料理ふぅしんるー': ['ふぅしんるー', 'ふうしんるぅ'],
  'トリミングカーTreat': ['ドッグサロンTreat', 'Treat'],
  'M’sトライ': ["M'sトライ", 'M’Sトライ'],
  'POPプロダクツ': ['P.O.Pプロダクツ'],
  '読宣WEST': ['読宣West', '読宣'],
  '上島町特別養護老人ホーム海光園': ['上島町が運営する特別養護老人ホーム', '上島町総務課、海光園'],
  'アースデイ・システム': ['アースデイシステム'],
  'ABCマート': ['ABC'],
};
const CANON_FIX_OF = {};
Object.keys(CANON_FIX).forEach((to) => CANON_FIX[to].forEach((from) => { CANON_FIX_OF[from.normalize('NFKC')] = to.normalize('NFKC'); }));

/**
 * 日報の顧客キーを、まとめやすい形にそろえる。
 *   「扶桑物流様への再アプローチ」→「扶桑物流」、「西福山病院(事務長」→「西福山病院」
 */
function canonKey_(key, master) {
  let k = String(key).normalize('NFKC').replace(/[\u200B-\u200D\uFEFF\u2022]/g, '').trim();
  if (CANON_FIX_OF[k]) return CANON_FIX_OF[k];
  k = k.replace(/^(.{2,}?)様.*$/, '$1');        // 「〇〇様〜」は〇〇まで
  k = k.replace(/^(.{2,}?)[(（].*$/, '$1');      // 括弧から後ろを外す
  k = k.replace(/(様案件|案件|様)$/, '').trim();
  if (master && master.length) {
    // 名簿の名前で始まり、そのあとに「の」「への」「案件」などが続くなら、名簿の名前にそろえる
    let best = '';
    master.forEach((m) => {
      if (m.key.length >= 2 && m.key.length > best.length && k.length > m.key.length &&
        k.indexOf(m.key) === 0 && AFTER_NAME.test(k.slice(m.key.length))) best = m.key;
    });
    if (best) k = best;
  }
  return CANON_FIX_OF[k] || k;
}

/** 名簿に載っていればその種別（MASTER_PRIORITY の順で優先）、なければ空文字 */
function lookupMaster_(key, list) {
  const k = String(key).normalize('NFKC').replace(/\s+/g, '');
  if (k.length < 2) return '';
  let found = '';
  list.forEach((m) => {
    const exact = m.key === key || m.key === k || m.full === k;
    // 部分一致は、短すぎる名前（「尾道市」など）で誤判定しないよう4文字以上に限る
    const partial = (k.length >= 4 && m.full.indexOf(k) >= 0) || (m.key.length >= 4 && k.indexOf(m.key) === 0);
    if (!exact && !partial) return;
    if (m.type === '取引先' && PUBLIC_BODY.test(k)) return;
    if (!found || MASTER_PRIORITY.indexOf(m.type) < MASTER_PRIORITY.indexOf(found)) found = m.type;
  });
  return found;
}

// 名簿にない名前を、会社・団体として実在するかで判定したもの（Claude が判定、2026-12）
const KNOWN_TYPES = {
  顧客: [
    'カーサザン', '満点市場', 'カラオケおあしす', '岩城島診療所', 'リンクス', 'アースデイ・システム', 'アースデイシステム', 'ポエック',
    'せとうちエステート', 'アイプラネット', 'あいみんペットメモリアル', 'あいみん', '広報おのみち', 'ニヤクウエスト', '東京海上日動火災保険',
    '東京海上日動', '平喜酒造', '神露酒造', '餅之助', 'スリール', 'リョービ', '備後茶量', 'トウショク', '日本運搬機械', '誠和', '野村鍍金',
    'あぶと観光汽船', 'うみとうみ', 'うみとうみへ', '新倉敷メディカルスクエア', '倉敷メディカルスクエア', 'カープランニング', 'カープランニング広島',
    'ジャパンマリンユナイテッド', 'JMU因島', 'ホリデー車検', '尾道ゴルフ観光', '福原水産', 'さすがや', 'エアポートエイジェンシー', 'エイシン',
    'メルシー', '中央交通', '村上りゅういち', '村上', '西川組', '西日本アニマルアシスト', '高須小PTA', '高西中PTA', 'NX備通', 'つだ接骨院',
    'アリアンスセキュリティー', 'アリアンスセキュリティ', 'セキュ', 'カルピオ', 'グローカルマーケティング', 'ケイビランド', 'ペットセレモニーあず',
    '三藤医療器', '内海エンジニアリング', '吾割安', '尾道警備保障', 'ABCマート', 'ABC', 'CHIHARA', 'CSK', 'M\'sトライ', 'M’sトライ',
    'M’Sトライ', 'STAYGOLD', 'はっけん', 'みはらポポロ', 'サムライコーポレーション', 'サンセイジェネリック', 'タッケン', 'トリミングカーTreat',
    'ドッグサロンTreat', 'Treat', 'ナティーク城山', 'ミネ技術', '三和製作', '冨士スタジオ', '太平交通', '居酒屋くら田', '島宿NEST',
    '広島空港', '瀬戸田青年部', '尾道しまなみ青年部', '百島診療所', '佐木島診療所', '穴吹カレッジ福山', '赤兎馬', 'AKATOBI',
    '銀座レモンフェア', '香りと甘みのフェスティバル', '狩猟フォーラム', 'BONDCYCLEみはら', 'HOPE', 'JFE', 'JTiC', 'SUIGUN',
    'TOPS吉津校', 'atama+三原', 'metoo', 'かも川手延べ素麺', 'すくらんぶる', 'ぽかぽかホーム', 'ゆうゆう今津', 'りあん', 'アンリミテッド',
    'アールヘアワークス', 'エイジュン', 'エスプリ', 'カムラック', 'カーブス', 'ケンハウス', 'ゲストハウスがみがみ', 'コインランドリー拓',
    'サービスネット広島', 'スズキ瀬戸内', 'スタートプロダクション', 'ツネイシLR', 'デ・クシナ', 'トーイン', 'フェザンレーヴ',
    'マッサージ治療院みつばち', 'マツダスタジアム', 'ミウラ', 'モトヒロ', 'ヤッサ饅頭', 'ライフサポートピース', 'リアース', 'リガレックス',
    'リビンズ藤井', 'リフォームたすかる', 'レストランnaif', 'ロックサービス・ライム', 'ワタナベ楽器', 'ヴィクトワール広島', '三好鉄工',
    '三菱トレーディング', '上島町特別養護老人ホーム海光園', '上島町が運営する特別養護老人ホーム', '中国精油', '中華料理ふぅしんるー',
    'ふぅしんるー', 'ふうしんるぅ', '備後創業', '大黒興産', '尾道観光連盟', '山陽マシン', '平成リフォーム', '廣幸', '接骨院極', '教文ゼミナール',
    '河野温泉', '相続遺言サポートかえで', '鹿島朝日福山キャンパス', '鉄板焼伊万里', '伊万里', 'クリーンアップサービス', 'オキ', '地主・藤井',
    '石井院', 'おふくろの店', 'ロイヤル', 'ケイビランド', 'ひろくま缶', '中林整形外科', 'みゆきレター', '中小企業家同友会事務局', '尾道市農林水産課', 'ひまわり工業', '広報おのみち4月号', '中央交通・島ごころ', '井田司法書士・SAWADA', '尾道ええもんや', 'ひがき眼科', 'ぎおん皮膚科', 'ひらはら会', 'すみはら塾', '伊万里・意匠変更', '瀬戸田カーニバルチラシの進行完結', '合同代行',
  ],
  取引先: [
    '読宣WEST', '読宣West', '読宣', '近宣', 'POPプロダクツ', 'P.O.Pプロダクツ', '広島テレビ', 'JRコミュニケーションズ', 'Jコミ', 'Jコミ/井原',
    'Jコミ本社', '中国新聞アド', 'DDDグラフィックス', '尾道市シルバー人材センター', '三和綜合印刷', '関西仮設', '藤井塗装', '表示灯', '交通新聞社', 'ティーエーシー', 'ティーエイシー', 'プリステ',
  ],
  '社内・その他': [
    'JR関係', 'JR媒体', 'JR関連', '尾道駅平額', '看板', 'マグネットシート', 'キャラ', '定期訪問', '自社システム開発', '挨拶回り', '顔つなぎ訪問',
    'システム改修', 'ポロシャツ', '営業書類', '営業詳細の引継ぎ', '総務', 'テーブルクロス', 'パンフレット', 'ベンチ広告', '会社携帯', 'インフラ',
    '屋外広告物点検', '引き継ぎ準備', '挨拶訪問', '納品', '自社システム改修', '診察券納品', 'Re', 'TS', '対象', '代案', '仮押さえ', '経緯', '追記',
    '訪問先', '懸念点', '次回予告', 'ヒアリング', '野立看板', '電照看板', '上塗りのみ', '上塗り+文字入れ', '中華料理', 'エステティックサロン',
    'ビジネスホテル', 'クッキー缶', '夜用メニュー5枚', 'LP制作', '応援広告LP', '検診DM', '検診リーフレット', 'バス停ベンチ', '石井表記', '自社システム',
    'ハート', '商店街', '市役所', '尾道市内', '尾道市関連', '府中市内', '福山駅北口エリア', '松永・赤坂エリア', '松永駅周辺', 'デザイン制作費の市場感',
    'PDF閲覧の効率化', '今後の布石', '保険提出用写真の手配依頼', '営業アプローチリスト', '営業ツール導入・説明', '営業ノウハウの伝達', '担当変更案',
    '明朝の直行施工立会い', '現状ヒアリング', '確実な受注・校了の獲得', '窓口変更に伴う営業見極め', '費用感提示', '足場幕制作の代替アプローチ',
    '連休明けからの重点進行', '会議・委員会', '受注・発注', '尾道郵便局', '郵便局', '運用フロー確定', '選管ルールの把握', '銀座店LP',
  ],
};
const KNOWN_TYPE_OF = {};
Object.keys(KNOWN_TYPES).forEach((t) => KNOWN_TYPES[t].forEach((n) => { KNOWN_TYPE_OF[n.normalize('NFKC')] = t; }));

// 自社の媒体・作業の言葉（社名の言葉が入っていなければ社内・その他）
const MEDIA_OR_TASK = /(駅|DS|看板|時刻表|ナビタ|媒体|ポスター|掲示板|平額|電照|納品|挨拶|訪問|引継|引き継|システム|提案|交渉|継続|準備|成果|懸念|リスク|戦略|方針|判断|追客|折衝|調整|集金|打合|打ち合|レクチャー|同行|指導|MTG|・・・|…|\?|？)/;

// アタックリスト（売上実績管理表）。顧客カルテに「提案の状況」として表示する
const ATTACK_SOURCE = { ss: '1mTO0zKQqVIBXQj6NU3Onl9XisDeh4yxd_3jbz9sLyoM', gid: 1137523268 };

/** アタックリストの行を、そろえた顧客キーごとにまとめる（6時間キャッシュ） */
function getAttackList_(master) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('ATTACK_LIST');
  if (hit) return JSON.parse(hit);
  const out = {};
  try {
    const sheet = openMasterSheet_(ATTACK_SOURCE, {});
    const values = sheet ? sheet.getDataRange().getDisplayValues() : [];
    const head = values.findIndex((r) => r.indexOf('会社名') >= 0);
    if (head >= 0) {
      const col = (name) => values[head].indexOf(name);
      const c = { name: col('会社名'), status: col('ステータス'), item: col('提案内容'), rank: col('確度'), note: col('現状'), cc: col('ｃｃ') };
      const get = (r, i) => (i >= 0 ? String(r[i] || '').trim() : '');
      values.slice(head + 1).forEach((r) => {
        const name = get(r, c.name);
        if (!name) return;
        const key = canonKey_(clientKey_(name), master);
        (out[key] = out[key] || []).push({
          name: name, status: get(r, c.status), item: get(r, c.item), rank: get(r, c.rank),
          note: get(r, c.note).slice(0, 200), cc: get(r, c.cc),
        });
      });
    }
  } catch (e) {
    Logger.log('アタックリストを読めませんでした: %s', e.message);
  }
  try { cache.put('ATTACK_LIST', JSON.stringify(out), 6 * 60 * 60); } catch (e) { /* 大きすぎるときは毎回読む */ }
  return out;
}

// 案件管理（★案件管理）。顧客カルテに「案件・制作」として表示する
const PROJECT_SOURCE = { ss: '1Sb7R0Ms2FCnUA9nVQj13mUzW4DwPlIdTnEmiok7120E', gid: 0 };

/**
 * 案件管理の明細行を案件IDごとにまとめ、そろえた顧客キーごとに返す（1時間キャッシュ）。
 * 原価・粗利はポータルに出さない。
 */
function getProjects_(master) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('PROJECTS');
  if (hit) return JSON.parse(hit);
  const out = {};
  try {
    const sheet = openMasterSheet_(PROJECT_SOURCE, {});
    const values = sheet ? sheet.getDataRange().getDisplayValues() : [];
    const head = values.findIndex((r) => r.indexOf('案件ID') >= 0 && r.indexOf('顧客名') >= 0);
    if (head >= 0) {
      const h = values[head].map((v) => String(v).replace(/\s+/g, ''));
      const col = (name) => h.indexOf(name);
      const c = {
        id: col('案件ID'), date: col('日付'), sales: col('担当営業'), client: col('顧客名'), contact: col('担当者'),
        title: col('件名'), status: col('ステータス'), item: col('商品・品名'), qty: col('数量'), unit: col('単位'),
        price: col('金額（売値）'), supplier: col('仕入先'), designer: col('デザイン製作者'), month: col('売上予定月'), kubun: col('区分'), newDeal: col('新規取引'),
        delivered: col('納品日'), done: col('完了日時'),
      };
      const get = (r, i) => (i >= 0 ? String(r[i] || '').trim() : '');
      const byId = {};
      values.slice(head + 1).forEach((r) => {
        const client = get(r, c.client);
        const id = get(r, c.id);
        if (!client || !id) return;
        let p = byId[id];
        if (!p) {
          p = byId[id] = {
            id: id, date: get(r, c.date).replace(/\//g, '-'), sales: get(r, c.sales), client: client, contact: get(r, c.contact),
            title: get(r, c.title), status: get(r, c.status), items: [], amount: 0, suppliers: [], designers: [],
            month: get(r, c.month), kubun: get(r, c.kubun), newDeal: get(r, c.newDeal), delivered: get(r, c.delivered).replace(/\//g, '-'), done: get(r, c.done).slice(0, 10).replace(/\//g, '-'),
          };
          const key = canonKey_(clientKey_(client), master);
          (out[key] = out[key] || []).push(p);
        }
        const item = get(r, c.item);
        if (item) p.items.push(item + (get(r, c.qty) ? ' ' + get(r, c.qty) + get(r, c.unit) : ''));
        p.amount += Number(get(r, c.price).replace(/[^\d.-]/g, '')) || 0;
        const sup = get(r, c.supplier), des = get(r, c.designer);
        if (sup && sup !== '社内' && p.suppliers.indexOf(sup) < 0) p.suppliers.push(sup);
        if (des && p.designers.indexOf(des) < 0) p.designers.push(des);
        if (!p.delivered) p.delivered = get(r, c.delivered).replace(/\//g, '-');
      });
    }
  } catch (e) {
    Logger.log('案件管理を読めませんでした: %s', e.message);
  }
  try { cache.put('PROJECTS', JSON.stringify(out), 60 * 60); } catch (e) { /* 大きすぎるときは毎回読む */ }
  return out;
}

/** 顧客キーの種別を自動で判定する：'顧客' | '見込み客' | '取引先' | '社内・その他' | '要確認' */
function classifyClient_(key, master) {
  const k = String(key).normalize('NFKC').trim();
  if (!k || k.length <= 1) return '社内・その他';
  if (KNOWN_TYPE_OF[k]) return KNOWN_TYPE_OF[k];
  const m = master ? lookupMaster_(k, master) : '';
  if (m) return m;
  const strongName = /(株式会社|病院|医院|クリニック|大学|学校|協会|組合|事務所|委員会|市役所|役場|課$|[店屋亭]$)/.test(k);
  if (NOT_CLIENT_PATTERN.test(k) && !strongName) return '社内・その他';
  if (MEDIA_OR_TASK.test(k) && !strongName) return '社内・その他';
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
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['既存顧客', '新規顧客', '見込み客', '顧客', '取引先', '社内・その他'], true)
    .setAllowInvalid(true).build();
  sheet.getRange('D2:D').setDataValidation(rule);
  const old = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues() : [];
  // 今の日報にない古いキーの行は、手で何か入れてある場合だけ残す
  const rows = old.filter((r) => keys[r[0]] || r[1] || r[3]);
  const listed = {};
  rows.forEach((r) => { listed[r[0]] = true; });
  Object.keys(keys).filter((k) => !listed[k]).sort().forEach((k) => rows.push([k, '', '', '']));

  const alias = {}, types = {}, stageFix = {};
  const master = getMasterList_();
  rows.forEach((r) => {
    r[2] = classifyClient_(r[0], master);
    if (r[1]) alias[String(r[0])] = String(r[1]);
    const d = String(r[3]);
    if (STAGES.indexOf(d) >= 0) {
      // 「既存顧客」「新規顧客」「見込み客」は顧客区分も手で決める
      stageFix[String(r[0])] = d;
      types[String(r[0])] = d === '見込み客' ? '見込み客' : '顧客';
    } else {
      types[String(r[0])] = CLIENT_TYPES.indexOf(d) >= 0 ? d : r[2];
    }
  });
  if (old.length > rows.length) sheet.getRange(2 + rows.length, 1, old.length - rows.length, 4).clearContent();
  if (rows.length) sheet.getRange(2, 1, rows.length, 4).setValues(rows);
  return { alias: alias, types: types, stageFix: stageFix, sheet: sheet };
}

/**
 * 確認用：顧客キーと件数・判定結果を、テキストファイル「顧客判定チェック.txt」に書き出す。
 * Claude にドライブ経由で読んでもらい、「要確認」を判定してもらうための材料。
 */
function exportClientKeys() {
  CacheService.getScriptCache().removeAll(['MASTER_LIST', 'ATTACK_LIST', 'PROJECTS']); // 名簿を読み直す
  const sheet = getNippoLog_();
  const counts = {};
  const canon = {};
  const master = getMasterList_();
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 5, sheet.getLastRow() - 1, 1).getValues().forEach((r) => {
      if (!r[0]) return;
      if (!(r[0] in canon)) canon[r[0]] = canonKey_(r[0], master);
      const k = canon[r[0]];
      if (k) counts[k] = (counts[k] || 0) + 1;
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

/**
 * 顧客区分を決める：取引の記録（日報の「受注・納品・契約…」、案件管理の完了・受注案件）があれば顧客、なければ見込み客。
 * 顧客のうち、取引の始まりが NEW_CLIENT_DAYS 日以内（または案件管理・日報で「新規」とある）なら新規顧客、それ以外は既存顧客。
 * 日報の記録が始まってすぐ（60日以内）から出てくる顧客は、それより前からの付き合いとみなして既存顧客にする。
 * 戻り値: { 顧客名: { stage, reason } }
 */
function judgeStages_(entries, projects, types, stageFix) {
  const today = Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd');
  const days = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 864e5);
  let dataStart = '';
  entries.forEach((e) => { if (e[0] && (!dataStart || e[0] < dataStart)) dataStart = e[0]; });
  const info = {};
  const get = (k) => info[k] || (info[k] = { first: '', deal: '', dealText: '', newHint: '', cont: '', contText: '' });
  entries.forEach((e) => {
    const s = get(e[3]);
    if (!s.first || e[0] < s.first) s.first = e[0];
    // 日報での書き方（「庵谷内科様の電柱看板継続」など）も合わせて見る
    const all = e[4] + ' ' + e[6];
    if (CONTINUE_WORDS.test(all) && !NO_CONTINUE_WORDS.test(all) && (!s.cont || e[0] > s.cont)) {
      s.cont = e[0]; s.contText = '日報 ' + e[0] + '（' + e[1] + '）「' + all.replace(/\s+/g, ' ').slice(0, 40) + '」';
    }
    // 解約・撤去の話があるなら、それまで契約していた（既存顧客）
    if (/(解約|撤去)/.test(all) && !/(撤去作業|撤去日|設置・撤去)/.test(all) && !s.ended) {
      s.ended = '日報 ' + e[0] + '（' + e[1] + '）「' + all.replace(/\s+/g, ' ').slice(0, 40) + '」';
    }
    if (e[2] === '明日の予定') return;
    const text = all;
    if (DEAL_WORDS.test(text) && !NO_DEAL_WORDS.test(text) && (!s.deal || e[0] < s.deal)) {
      s.deal = e[0]; s.dealText = '日報 ' + e[0] + '（' + e[1] + '）「' + text.slice(0, 40) + '」';
    }
    if (NEW_DEAL_WORDS.test(text) && !s.newHint) s.newHint = '日報 ' + e[0] + '「' + text.slice(0, 40) + '」';
  });
  Object.keys(projects).forEach((k) => {
    const s = get(k);
    projects[k].forEach((p) => {
      if (p.date && (!s.first || p.date < s.first)) s.first = p.date;
      const lost = /失注|中止|キャンセル|不採用/.test(p.status);
      const won = !lost && !/見積|提案|検討/.test(p.status);
      if (won && p.date && (!s.deal || p.date < s.deal)) { s.deal = p.date; s.dealText = '案件 ' + p.date + '「' + (p.title || p.items[0] || '') + '」' + p.status; }
      if (won && (/新/.test(p.newDeal) || /^新/.test(p.newDeal)) && !s.newHint) s.newHint = '案件管理の新規取引「' + (p.title || '') + '」';
    });
  });
  const out = {};
  Object.keys(types).forEach((k) => {
    const t = types[k];
    if (stageFix[k]) { out[k] = { stage: stageFix[k], reason: '名寄せシートで指定' }; return; }
    if (t === '取引先' || t === '社内・その他') return;
    const s = info[k] || get(k);
    if (s.cont) {
      out[k] = { stage: '既存顧客', reason: '継続中の契約 ' + s.contText + (s.deal ? '・取引 ' + s.dealText : '') };
      return;
    }
    if (!s.deal && s.ended) {
      out[k] = { stage: '既存顧客', reason: '解約・撤去の話あり（それまで契約）' + s.ended };
      return;
    }
    if (!s.deal) {
      out[k] = { stage: '見込み客', reason: '取引の記録（受注・納品・契約・継続など）が見つからない' + (s.first ? '・初出 ' + s.first : '') };
      return;
    }
    const lateStart = s.first && dataStart && days(dataStart, s.first) > 60;
    if (s.newHint || (lateStart && days(s.first, today) <= NEW_CLIENT_DAYS)) {
      out[k] = { stage: '新規顧客', reason: (s.newHint || '初出 ' + s.first + '（' + days(s.first, today) + '日前）') + '・取引 ' + s.dealText };
    } else {
      out[k] = { stage: '既存顧客', reason: '取引 ' + s.dealText + (lateStart ? '・初出 ' + s.first : '・日報の記録開始時から登場') };
    }
  });
  return out;
}

/** ポータル用：顧客カルテのデータ */
function getNippoData() {
  const sheet = getNippoLog_();
  const ss = sheet.getParent();
  const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues() : [];
  const master = getMasterList_();
  const canon = {};
  const keys = {};
  rows.forEach((r) => {
    if (!r[4]) return;
    if (!(r[4] in canon)) canon[r[4]] = canonKey_(r[4], master);
    if (canon[r[4]]) keys[canon[r[4]]] = true;
  });
  const info = refreshAliasSheet_(ss, keys);

  const entries = [];
  const types = {};
  rows.forEach((r) => {
    if (!r[4] || !canon[r[4]]) return; // 顧客名のない行はカルテに出さない
    const c = canon[r[4]];
    const key = info.alias[c] || info.alias[r[4]] || c;
    // まとめた先の種別は、まとめる前のどれかが「顧客」ならその種別を優先
    const t = info.types[c] || '要確認';
    if (!types[key] || CLIENT_TYPES.indexOf(t) < CLIENT_TYPES.indexOf(types[key])) types[key] = t;
    const date = r[0] instanceof Date ? Utilities.formatDate(r[0], CONFIG.TZ, 'yyyy-MM-dd') : String(r[0]);
    entries.push([date, String(r[1]), String(r[2]), key, String(r[3]), String(r[5]), String(r[6]).slice(0, 600)]);
  });
  // 案件管理の案件（まとめる名前にそろえる）。日報に出てこない顧客は種別を判定して足す
  const projRaw = getProjects_(master);
  const projects = {};
  Object.keys(projRaw).forEach((k) => {
    const key = info.alias[k] || k;
    projects[key] = (projects[key] || []).concat(projRaw[k]);
    if (!types[key]) types[key] = info.types[k] || classifyClient_(k, master);
  });
  const stageFix = {};
  Object.keys(info.stageFix).forEach((k) => { stageFix[info.alias[k] || k] = info.stageFix[k]; });
  const stages = judgeStages_(entries, projects, types, stageFix);

  // アタックリストの状況（まとめる名前にそろえる）
  const attackRaw = getAttackList_(master);
  const attack = {};
  Object.keys(attackRaw).forEach((k) => {
    const key = info.alias[k] || k;
    attack[key] = (attack[key] || []).concat(attackRaw[k]);
  });
  return {
    entries: entries, types: types, stages: stages, attack: attack, projects: projects, url: ss.getUrl(),
    projectUrl: 'https://docs.google.com/spreadsheets/d/' + PROJECT_SOURCE.ss + '/edit#gid=' + PROJECT_SOURCE.gid,
  };
}

/** 確認用：顧客区分（既存顧客・新規顧客・見込み客）と根拠を「顧客区分チェック.txt」に書き出す */
function exportStages() {
  CacheService.getScriptCache().removeAll(['MASTER_LIST', 'ATTACK_LIST', 'PROJECTS']);
  const d = getNippoData();
  const count = {};
  d.entries.forEach((e) => { count[e[3]] = (count[e[3]] || 0) + 1; });
  const keys = Object.keys(d.stages).sort((a, b) =>
    STAGES.indexOf(d.stages[a].stage) - STAGES.indexOf(d.stages[b].stage) || (count[b] || 0) - (count[a] || 0));
  const total = {};
  keys.forEach((k) => { total[d.stages[k].stage] = (total[d.stages[k].stage] || 0) + 1; });
  const text = '件数: ' + JSON.stringify(total) + '\n区分\t日報件数\t案件数\t顧客\t根拠\n' +
    keys.map((k) => [d.stages[k].stage, count[k] || 0, (d.projects[k] || []).length, k, d.stages[k].reason].join('\t')).join('\n');
  const root = DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);
  const old = findLive_(root.getFilesByName('顧客区分チェック.txt'));
  if (old) old.setContent(text); else root.createFile('顧客区分チェック.txt', text, MimeType.PLAIN_TEXT);
  Logger.log('顧客区分チェック.txt を書き出しました: %s', JSON.stringify(total));
}
