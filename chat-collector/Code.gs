/**
 * Googleチャット「営業部」の画像・動画を共有ドライブへ自動で振り分けて保存するスクリプト
 *
 * 振り分けルール（投稿文で判定。本文のない画像は、同じ人が30分以内に書いた直前の投稿文で判定）:
 *   1. 放映確認（福山駅DS）
 *        「DS」「デジタルサイネージ」を含む投稿、または「北口」「南口」を含む短い投稿
 *        → 01_放映確認/福山駅_DS/2026/12月/北口/
 *        （北口・南口が分からないもの → 01_放映確認/福山駅_DS/_要確認/2026-12/）
 *   2. 作業報告（設置・撤去・意匠変更・展示など）
 *        → 02_作業報告/東福山駅/2026/  （駅名が分からないもの → 02_作業報告/その他/）
 *   3. それ以外の画像（名刺など）→ 保存しない
 *
 * 資料（PDF・PowerPoint・Excelなど画像・動画以外の添付）:
 *   - 投稿文かファイル名に「Jコミ」「メディアガイド」「mg_chugoku」 → 03_Jコミ資料/
 *   - ファイル名に「空枠」「一覧」「料金改定」「スケジュール」     → 04_空き枠・料金表/
 *   - それ以外のPowerPoint                                       → 05_企画書・媒体資料/福山駅/
 *   - それ以外                                                   → 06_その他資料/
 *   保存した資料はスプレッドシート「資料一覧（自動更新）」に1行ずつ記録し、
 *   同じ資料（日付や「〇」を除いたファイル名が同じもの）の中で一番新しいものに「最新」と表示する。
 *   03〜06のフォルダに手で置いた資料も、次の回収のときに「出所：手動アップロード」として一覧に載る。
 *
 * 保存したファイルの「説明」に投稿文を入れるので、ドライブの検索で本文からも探せる。
 */

const CONFIG = {
  // チャットスペースの表示名（SPACE_NAME が空のときに名前で探す）
  SPACE_DISPLAY_NAME: '営業部',
  // findSpaces() で調べた 'spaces/XXXXXXXX' を入れると確実です
  SPACE_NAME: 'spaces/AAQAbdJe1Vk',
  // 共有ドライブ「鉄道広告ナレッジ」のフォルダID（URLの folders/ の後ろ）
  ROOT_FOLDER_ID: '1Rispr0o16P6s325AcvFCX0iw6Ecxtf_d',
  // 投稿文を書いてから何分以内の画像・動画をその投稿の続きとみなすか
  LABEL_WINDOW_MINUTES: 30,
  // 「北口」「南口」だけの投稿を放映確認とみなす本文の長さ（これより長い報告文は対象外）
  SHORT_POST_LENGTH: 30,
  // 1回の実行で処理する時間（Apps Scriptの上限6分より短く）
  MAX_RUNTIME_MS: 5 * 60 * 1000,
  TZ: 'Asia/Tokyo',
};

const LOCATIONS = ['北口', '南口'];
// 駅名の候補（長い名前を先に。「東福山」が「福山」と判定されないように）
const STATIONS = ['東福山', '東尾道', '新尾道', '福山', '尾道', '松永', '岡山', '倉敷',
  '笠岡', '広島', '寺家', '里庄', '鴨方', '新倉敷', '大門', '備後赤坂'];
const DS_PATTERN = /DS|サイネージ/;
const WORK_PATTERN = /設置|撤去|意匠変更|展示|貼り?替|張り?替|掲出|作業/;
const BROADCAST_FOLDER = '01_放映確認';
const DS_FOLDER = '福山駅_DS';
const WORK_FOLDER = '02_作業報告';
const UNSORTED_FOLDER = '_要確認';

const JCOMI_PATTERN = /Jコミ|ジェイコミ|メディアガイド|mg_chugoku/i;
const PRICE_PATTERN = /空枠|空き枠|一覧|料金改定|スケジュール/;
const JCOMI_FOLDER = '03_Jコミ資料';
const PRICE_FOLDER = '04_空き枠・料金表';
const PROPOSAL_FOLDER = '05_企画書・媒体資料';
const OTHER_DOC_FOLDER = '06_その他資料';
const DOC_LOG_NAME = '資料一覧（自動更新）';
const DOC_LOG_HEADER = ['投稿日時', '種類', '駅', '資料名（まとめ用）', '状態', 'ファイル名', '投稿文', 'リンク', '出所'];
const SOURCE_CHAT = '営業部チャット';
const SOURCE_MANUAL = '手動アップロード';
// 手動で置かれた資料を探すフォルダと、その種類
const DOC_FOLDERS = [
  { folder: JCOMI_FOLDER, kind: 'Jコミ資料' },
  { folder: PRICE_FOLDER, kind: '空き枠・料金表' },
  { folder: PROPOSAL_FOLDER, kind: '企画書・媒体資料' },
  { folder: OTHER_DOC_FOLDER, kind: 'その他資料' },
];

/** メイン処理：前回の続きから新しい投稿を回収する（トリガーで定期実行） */
function collect() {
  const startedAt = Date.now();
  const props = PropertiesService.getScriptProperties();
  const space = getSpaceName_();
  const root = DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);

  let lastTime = props.getProperty('LAST_CREATE_TIME');
  const labels = JSON.parse(props.getProperty('LABELS') || '{}');
  const stats = { messages: 0, saved: 0, skipped: 0, failed: 0 };

  const saveState = () => {
    if (lastTime) props.setProperty('LAST_CREATE_TIME', lastTime);
    props.setProperty('LABELS', JSON.stringify(labels));
  };

  // ページ送り中は条件を変えてはいけない（変えると Invalid page token になる）
  const filter = lastTime ? `createTime > "${lastTime}"` : '';
  let pageToken;
  do {
    const opts = { pageSize: 100, orderBy: 'createTime ASC' };
    if (filter) opts.filter = filter;
    if (pageToken) opts.pageToken = pageToken;

    const res = Chat.Spaces.Messages.list(space, opts);
    for (const msg of res.messages || []) {
      if (Date.now() - startedAt > CONFIG.MAX_RUNTIME_MS) {
        saveState();
        Logger.log('時間切れのため中断（次回の実行で続きから再開）: %s', JSON.stringify(stats));
        return;
      }
      processMessage_(msg, root, labels, stats);
      lastTime = msg.createTime;
      stats.messages++;
    }
    saveState();
    pageToken = res.nextPageToken;
  } while (pageToken);

  // ドライブに直接置かれた資料も資料一覧に載せる
  stats.manual = scanManualUploads_(root);
  // 日報スペースも回収する（Nippo.gs）
  stats.nippo = collectNippo_(startedAt).rows;
  Logger.log('完了: %s', JSON.stringify(stats));
}

function findStation_(text) {
  const st = STATIONS.find((s) => text.includes(s));
  return st ? st + '駅' : null;
}

/** 投稿文から種類を判定する。戻り値: { cat: 'ds'|'work'|null, loc, station } */
function classify_(text) {
  const loc = LOCATIONS.find((l) => text.includes(l)) || null;
  const station = findStation_(text);
  if (DS_PATTERN.test(text)) return { cat: 'ds', loc: loc, station: station };
  if (WORK_PATTERN.test(text)) return { cat: 'work', loc: loc, station: station };
  if (loc && text.length <= CONFIG.SHORT_POST_LENGTH) return { cat: 'ds', loc: loc, station: station };
  return { cat: null, loc: loc, station: station };
}

function processMessage_(msg, root, labels, stats) {
  // 全角の「ＤＳ」なども半角にそろえて判定する
  const text = (msg.text || '').normalize('NFKC').trim();
  const sender = (msg.sender && msg.sender.name) || 'unknown';
  const time = new Date(msg.createTime);

  // 本文があれば、この人の「今の話題」として覚える
  if (text) labels[sender] = Object.assign(classify_(text), { text: text.slice(0, 500), time: time.getTime() });

  const attachments = msg.attachment || [];
  if (attachments.length === 0) return;

  // 本文がなければ、30分以内の同じ人の直前の投稿文を引き継ぐ
  const label = labels[sender];
  const fresh = label && time.getTime() - label.time <= CONFIG.LABEL_WINDOW_MINUTES * 60 * 1000;
  if (fresh) label.time = time.getTime(); // 連続投稿中は期限を延長

  const isMedia = (a) => /^(image|video)\//.test(a.contentType || '');
  attachments.filter((a) => !isMedia(a))
    .forEach((att) => saveDoc_(att, root, time, fresh ? label.text : '', stats));

  const media = attachments.filter(isMedia);
  if (media.length === 0) return;
  if (!fresh || !label.cat) {
    stats.ignored = (stats.ignored || 0) + media.length; // 放映確認・作業報告ではない画像
    return;
  }

  const yyyy = Utilities.formatDate(time, CONFIG.TZ, 'yyyy');
  const date = Utilities.formatDate(time, CONFIG.TZ, 'yyyy-MM-dd');
  let folder, tag;
  if (label.cat === 'ds') {
    tag = label.loc || '場所不明';
    folder = label.loc
      ? getFolderPath_(root, [BROADCAST_FOLDER, DS_FOLDER, yyyy, Utilities.formatDate(time, CONFIG.TZ, 'M') + '月', label.loc])
      : getFolderPath_(root, [BROADCAST_FOLDER, DS_FOLDER, UNSORTED_FOLDER, Utilities.formatDate(time, CONFIG.TZ, 'yyyy-MM')]);
  } else {
    tag = label.station || 'その他';
    folder = getFolderPath_(root, [WORK_FOLDER, label.station || 'その他', yyyy]);
  }

  const msgId = msg.name.split('/').pop();
  media.forEach((att, i) => {
    const fileName = `${date}_${tag}_${msgId}_${i + 1}_${att.contentName || 'file'}`;
    const result = saveAttachment_(att, folder, fileName, label.text);
    stats[result]++;
  });
}

/** 資料の種類と保存先を決める */
function classifyDoc_(name, text, contentType) {
  const station = findStation_(name) || findStation_(text);
  if (JCOMI_PATTERN.test(name + ' ' + text)) return { kind: 'Jコミ資料', path: [JCOMI_FOLDER], station: station };
  if (PRICE_PATTERN.test(name)) return { kind: '空き枠・料金表', path: [PRICE_FOLDER], station: station };
  if (/presentation|powerpoint/.test(contentType)) {
    return { kind: '企画書・媒体資料', path: [PROPOSAL_FOLDER, station || 'その他'], station: station };
  }
  return { kind: 'その他資料', path: [OTHER_DOC_FOLDER], station: station };
}

/** 同じ資料の版を見分けるための名前（拡張子・日付・先頭の「〇」などを取り除く） */
function groupKey_(name) {
  return name.normalize('NFKC')
    .replace(/\.[A-Za-z0-9]{2,5}$/, '')
    .replace(/(?<!\d)20\d{6}(?!\d)/g, '')    // 20260323
    .replace(/(?<!\d)\d{6}(?!\d)/g, '')       // 260821
    .replace(/(?<!\d)20\d{2}(?![年\d])/g, '') // 2026（「2026年度」は残す）
    .replace(/\(\d+\)$/, '')                  // コピー(1)
    .replace(/^[〇○◯◎\s_\-]+/, '')
    .replace(/[\s_\-]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function saveDoc_(att, root, time, text, stats) {
  const name = (att.contentName || 'file').normalize('NFKC');
  const doc = classifyDoc_(name, text, att.contentType || '');
  const folder = getFolderPath_(root, doc.path);
  const fileName = `${Utilities.formatDate(time, CONFIG.TZ, 'yyyy-MM-dd')}_${att.contentName || 'file'}`;
  const result = saveAttachment_(att, folder, fileName, text);
  stats[result]++;
  if (result !== 'saved') return;

  const file = findLive_(folder.getFilesByName(fileName));
  appendDocRow_(getDocLog_(root), {
    time: time, kind: doc.kind, station: doc.station, group: groupKey_(name),
    fileName: fileName, text: text, url: file ? file.getUrl() : '', source: SOURCE_CHAT,
  });
}

/** 資料一覧に1行追加する */
function appendDocRow_(sheet, d) {
  const row = sheet.getLastRow() + 1;
  const safe = (v) => (/^[=+\-@]/.test(v) ? "'" + v : v); // 数式と誤解されないように
  sheet.getRange(row, 1, 1, DOC_LOG_HEADER.length).setValues([[
    d.time, d.kind, d.station || '', safe(d.group), '', safe(d.fileName), safe((d.text || '').slice(0, 300)),
    d.url, d.source,
  ]]);
  sheet.getRange(row, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  // 同じ資料名で、これより新しい投稿がなければ「最新」
  sheet.getRange(row, 5).setFormula(`=IF(COUNTIFS(D:D,D${row},A:A,">"&A${row})=0,"最新","旧版")`);
}

/**
 * 03〜06の資料フォルダに直接置かれたファイルのうち、資料一覧にまだないものを追加する。
 * 出所は「手動アップロード」、日時はファイルを置いた日時、投稿文はファイルの「説明」。
 * 戻り値: 追加した件数
 */
function scanManualUploads_(root) {
  const sheet = getDocLog_(root);
  const known = {};
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 8, sheet.getLastRow() - 1, 1).getValues().forEach((r) => {
      const m = String(r[0]).match(/[-\w]{25,}/);
      if (m) known[m[0]] = true;
    });
  }
  known[sheet.getParent().getId()] = true;

  const found = [];
  const walk = (folder, kind, station) => {
    const files = folder.getFiles();
    while (files.hasNext()) {
      const f = files.next();
      if (!f.isTrashed() && !known[f.getId()]) found.push({ f: f, kind: kind, station: station });
    }
    const subs = folder.getFolders();
    while (subs.hasNext()) {
      const sub = subs.next();
      if (!sub.isTrashed()) walk(sub, kind, station || (/駅$/.test(sub.getName()) ? sub.getName() : null));
    }
  };
  DOC_FOLDERS.forEach((d) => {
    const folder = findLive_(root.getFoldersByName(d.folder));
    if (folder) walk(folder, d.kind, null);
  });

  found.sort((x, y) => x.f.getDateCreated() - y.f.getDateCreated()).forEach((x) => {
    const name = x.f.getName().normalize('NFKC');
    appendDocRow_(sheet, {
      time: x.f.getDateCreated(), kind: x.kind, station: findStation_(name) || x.station,
      group: groupKey_(name), fileName: x.f.getName(), text: x.f.getDescription() || '',
      url: x.f.getUrl(), source: SOURCE_MANUAL,
    });
  });
  return found.length;
}

/** 資料一覧のスプレッドシートを開く（なければ保存先フォルダに作る） */
function getDocLog_(root) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('DOC_LOG_ID');
  if (id) {
    try {
      if (!DriveApp.getFileById(id).isTrashed()) {
        const ss = SpreadsheetApp.openById(id);
        return upgradeDocLog_(ss.getSheetByName('資料一覧') || ss.getSheets()[0]);
      }
    } catch (e) { /* 削除されていたら作り直す */ }
  }
  const ss = SpreadsheetApp.create(DOC_LOG_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(root);
  const sheet = ss.getSheets()[0];
  sheet.setName('資料一覧');
  sheet.setFrozenRows(1); // 見出し・色分けは upgradeDocLog_ で付ける
  sheet.setColumnWidth(4, 260);
  sheet.setColumnWidth(6, 320);
  sheet.setColumnWidth(7, 360);
  props.setProperty('DOC_LOG_ID', ss.getId());
  return upgradeDocLog_(sheet);
}

/** 古い形の資料一覧に「出所」列と「最新版」シートを足す */
function upgradeDocLog_(sheet) {
  if (sheet.getRange(1, 9).getValue() !== '出所') {
    sheet.getRange(1, 1, 1, DOC_LOG_HEADER.length).setValues([DOC_LOG_HEADER]).setFontWeight('bold');
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 9, sheet.getLastRow() - 1, 1).setValue(SOURCE_CHAT); // これまでの行はすべてチャットから
    }
    sheet.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$E2="旧版"')
        .setFontColor('#999999').setRanges([sheet.getRange('A2:I')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$E2="最新"')
        .setBackground('#e6f4ea').setRanges([sheet.getRange('E2:E')]).build(),
    ]);
  }
  const ss = sheet.getParent();
  if (!ss.getSheetByName('最新版')) {
    // ポータルに埋め込む用：最新の資料だけを新しい順に表示
    const latest = ss.insertSheet('最新版');
    latest.getRange(1, 1, 1, DOC_LOG_HEADER.length).setValues([DOC_LOG_HEADER]).setFontWeight('bold');
    latest.setFrozenRows(1);
    latest.getRange('A2').setFormula(`=IFERROR(SORT(FILTER('${sheet.getName()}'!A2:I,'${sheet.getName()}'!E2:E="最新"),1,FALSE),"")`);
    latest.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm');
    latest.setColumnWidth(4, 260);
    latest.setColumnWidth(6, 320);
    latest.setColumnWidth(7, 360);
  }
  return sheet;
}

/** 添付を1件保存する。戻り値: 'saved' | 'skipped' | 'failed' */
function saveAttachment_(att, folder, fileName, description) {
  if (findLive_(folder.getFilesByName(fileName))) return 'skipped'; // 保存済み

  try {
    if (att.source === 'DRIVE_FILE' && att.driveDataRef) {
      DriveApp.getFileById(att.driveDataRef.driveFileId).makeCopy(fileName, folder).setDescription(description || '');
      return 'saved';
    }
    const resourceName = encodeURIComponent(att.attachmentDataRef.resourceName).replace(/%2F/g, '/');
    const res = UrlFetchApp.fetch(
      `https://chat.googleapis.com/v1/media/${resourceName}?alt=media`,
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) {
      throw new Error(`HTTP ${res.getResponseCode()}: ${res.getContentText().slice(0, 200)}`);
    }
    folder.createFile(res.getBlob().setName(fileName)).setDescription(description || '');
    return 'saved';
  } catch (e) {
    // 50MBを超える動画などは失敗する → ログを見て手動で保存
    Logger.log('保存失敗 %s: %s', fileName, e.message);
    return 'failed';
  }
}

function getFolderPath_(root, parts) {
  let folder = root;
  for (const name of parts) {
    folder = findLive_(folder.getFoldersByName(name)) || folder.createFolder(name);
  }
  return folder;
}

/** ゴミ箱に入っていない最初の1件を返す（ゴミ箱の中のものも検索に出てくるため） */
function findLive_(it) {
  while (it.hasNext()) {
    const item = it.next();
    if (!item.isTrashed()) return item;
  }
  return null;
}

function getSpaceName_() {
  if (CONFIG.SPACE_NAME) return CONFIG.SPACE_NAME;
  let pageToken;
  do {
    const res = Chat.Spaces.list(pageToken ? { pageSize: 100, pageToken } : { pageSize: 100 });
    const hit = (res.spaces || []).find((s) => s.displayName === CONFIG.SPACE_DISPLAY_NAME);
    if (hit) return hit.name;
    pageToken = res.nextPageToken;
  } while (pageToken);
  throw new Error(`スペース「${CONFIG.SPACE_DISPLAY_NAME}」が見つかりません。findSpaces() で確認してください`);
}

// ---- 初期設定用（エディタから手動で実行） ----

/** 参加しているスペースの一覧をログに出す（SPACE_NAME を調べる用） */
function findSpaces() {
  let pageToken;
  do {
    const res = Chat.Spaces.list(pageToken ? { pageSize: 100, pageToken } : { pageSize: 100 });
    (res.spaces || []).forEach((s) => Logger.log('%s\t%s', s.displayName || '(DM)', s.name));
    pageToken = res.nextPageToken;
  } while (pageToken);
}

/** 1時間ごとに collect を実行するトリガーを作る */
function setupTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'collect')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('collect').timeBased().everyHours(1).create();
  Logger.log('トリガーを設定しました（1時間ごと）');
}

/** 最初から回収し直したいときに実行（保存済みファイルは重複保存されません） */
function resetCheckpoint() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('LAST_CREATE_TIME');
  props.deleteProperty('LABELS');
  Logger.log('チェックポイントをリセットしました');
}

// ---- 調査用（エディタから手動で実行） ----

/**
 * 画像・動画つきの投稿を調べ、どんな書き方で投稿されているかをログに出す。
 * 他の媒体の振り分けルールを作るための材料にする（ファイルは保存しない）。
 */
function surveyPosts() {
  const space = getSpaceName_();
  const lastText = {}; // sender -> { text, time }
  const byText = {};   // 投稿文 -> { count, first, last }
  const stations = {}; // 「○○駅」 -> 件数

  let pageToken;
  do {
    const opts = { pageSize: 100, orderBy: 'createTime ASC' };
    if (pageToken) opts.pageToken = pageToken;
    const res = Chat.Spaces.Messages.list(space, opts);
    for (const msg of res.messages || []) {
      const text = (msg.text || '').normalize('NFKC').replace(/\s+/g, ' ').trim();
      const sender = (msg.sender && msg.sender.name) || 'unknown';
      const time = new Date(msg.createTime);
      if (text) lastText[sender] = { text: text, time: time.getTime() };

      (text.match(/[一-龠ぁ-んァ-ヶA-Za-z]{1,6}駅/g) || []).forEach((s) => {
        stations[s] = (stations[s] || 0) + 1;
      });

      const media = (msg.attachment || []).filter((a) => /^(image|video)\//.test(a.contentType || ''));
      if (media.length === 0) continue;

      // 本文がなければ、30分以内の同じ人の直前の投稿文を使う
      let t = text;
      const last = lastText[sender];
      if (!t && last && time.getTime() - last.time <= CONFIG.LABEL_WINDOW_MINUTES * 60 * 1000) {
        t = '（直前）' + last.text;
      }
      const key = (t || '（本文なし）').slice(0, 60);
      const day = Utilities.formatDate(time, CONFIG.TZ, 'yyyy-MM-dd');
      const e = byText[key] || (byText[key] = { count: 0, first: day, last: day });
      e.count += media.length;
      e.last = day;
    }
    pageToken = res.nextPageToken;
  } while (pageToken);

  Logger.log('===== 出てきた駅名（件数） =====');
  Object.keys(stations).sort((a, b) => stations[b] - stations[a])
    .forEach((s) => Logger.log('%s\t%s', s, stations[s]));

  Logger.log('===== 画像・動画つき投稿の書き方（画像数 / 最初 / 最後 / 本文） =====');
  Object.keys(byText).sort((a, b) => byText[b].count - byText[a].count)
    .forEach((k) => Logger.log('%s枚\t%s\t%s\t%s', byText[k].count, byText[k].first, byText[k].last, k));
}

/**
 * 画像・動画以外の添付（PDF・スライドなど）と、本文に貼られたドライブのリンクを一覧にする。
 * Jコミ資料・企画書の振り分けルールを作るための材料にする（ファイルは保存しない）。
 */
function surveyDocs() {
  const space = getSpaceName_();
  const kinds = {}; // ファイルの種類 -> 件数
  let pageToken;
  Logger.log('===== 日付 / 添付orリンク / 種類 / ファイル名 / 本文 =====');
  do {
    const opts = { pageSize: 100, orderBy: 'createTime ASC' };
    if (pageToken) opts.pageToken = pageToken;
    const res = Chat.Spaces.Messages.list(space, opts);
    for (const msg of res.messages || []) {
      const text = (msg.text || '').normalize('NFKC').replace(/\s+/g, ' ').trim();
      const day = Utilities.formatDate(new Date(msg.createTime), CONFIG.TZ, 'yyyy-MM-dd');
      const snippet = text.replace(/https?:\/\/\S+/g, '[URL]').slice(0, 40);

      (msg.attachment || [])
        .filter((a) => !/^(image|video)\//.test(a.contentType || ''))
        .forEach((a) => {
          const kind = a.contentType || '不明';
          kinds[kind] = (kinds[kind] || 0) + 1;
          Logger.log('%s\t添付(%s)\t%s\t%s\t%s', day, a.source === 'DRIVE_FILE' ? 'ドライブ' : 'アップロード',
            kind, a.contentName || '', snippet);
        });

      (text.match(/https:\/\/(docs|drive)\.google\.com\/\S+/g) || []).forEach((url) => {
        const m = url.match(/\/d\/([\w-]{20,})|[?&]id=([\w-]{20,})|\/folders\/([\w-]{20,})/);
        let name = '（名前を取得できず）';
        let kind = 'リンク';
        if (m) {
          const id = m[1] || m[2] || m[3];
          try {
            const f = m[3] ? DriveApp.getFolderById(id) : DriveApp.getFileById(id);
            name = f.getName();
            kind = m[3] ? 'フォルダ' : f.getMimeType();
          } catch (e) { /* 権限がないファイル */ }
        }
        kinds[kind] = (kinds[kind] || 0) + 1;
        Logger.log('%s\tリンク\t%s\t%s\t%s', day, kind, name, snippet);
      });
    }
    pageToken = res.nextPageToken;
  } while (pageToken);

  Logger.log('===== 種類ごとの件数 =====');
  Object.keys(kinds).forEach((k) => Logger.log('%s\t%s', k, kinds[k]));
}

// ---- 文章の書き方の調査（日報など） ----

const NIPPO_SPACE_NAME = 'spaces/AAQA41o08UY'; // 「日報」スペース

/** 「日報」スペースの投稿の書き方を調べる */
function surveyNippo() { surveyText_(NIPPO_SPACE_NAME); }

/** 「営業部」スペースの投稿の書き方を調べる */
function surveyEigyo() { surveyText_(getSpaceName_()); }

/**
 * 投稿の書き方の規則性を調べてログに出す（何も保存しない）。
 *   1. 人ごとの投稿数・期間（送信者はIDで表示。名前が取れる場合は名前も）
 *   2. 曜日・時間帯ごとの投稿数
 *   3. 「訪問先：」のような「見出し：」の形の行がどれくらい使われているか
 *   4. 最近の投稿の例（改行は ⏎ で表示）
 */
function surveyText_(space) {
  const SAMPLE = 25;      // 例として出す投稿の数
  const SAMPLE_LEN = 400; // 例1件あたりの文字数
  const senders = {}, weekdays = {}, hours = {}, heads = {};
  const all = [];
  let total = 0, withText = 0, lengthSum = 0;

  let pageToken;
  do {
    const opts = { pageSize: 100, orderBy: 'createTime ASC' };
    if (pageToken) opts.pageToken = pageToken;
    const res = Chat.Spaces.Messages.list(space, opts);
    for (const msg of res.messages || []) {
      total++;
      const text = (msg.text || '').normalize('NFKC').trim();
      const time = new Date(msg.createTime);
      const id = (msg.sender && msg.sender.name || 'unknown').replace('users/', '');
      const who = (msg.sender && msg.sender.displayName ? msg.sender.displayName + ' ' : '') + '(' + id.slice(-6) + ')';
      const day = Utilities.formatDate(time, CONFIG.TZ, 'yyyy-MM-dd');

      const s = senders[who] || (senders[who] = { count: 0, first: day, last: day });
      s.count++; s.last = day;
      const wd = '日月火水木金土'[Number(Utilities.formatDate(time, CONFIG.TZ, 'u')) % 7];
      weekdays[wd] = (weekdays[wd] || 0) + 1;
      const h = Utilities.formatDate(time, CONFIG.TZ, 'HH') + '時';
      hours[h] = (hours[h] || 0) + 1;

      if (!text) continue;
      withText++;
      lengthSum += text.length;
      // 「見出し：」「【見出し】」「■見出し」の形の行を数える（1投稿で同じ見出しは1回）
      const seen = {};
      text.split('\n').forEach((line) => {
        const m = line.trim().match(/^(?:[■□●○◆◇・\-\*]\s*)?(?:【([^】]{1,12})】|([^\s:：]{1,12})\s*[:：])/);
        const head = m && (m[1] || m[2]);
        if (head && !/^https?$/.test(head) && !seen[head]) { seen[head] = true; heads[head] = (heads[head] || 0) + 1; }
      });
      all.push({ day: day, hm: Utilities.formatDate(time, CONFIG.TZ, 'HH:mm'), who: who, text: text });
    }
    pageToken = res.nextPageToken;
  } while (pageToken);

  const sortDesc = (obj, key) => Object.keys(obj).sort((a, b) => (key ? obj[b][key] - obj[a][key] : obj[b] - obj[a]));
  Logger.log('===== 全体 =====');
  Logger.log('投稿 %s件（文章あり %s件）、平均 %s文字', total, withText, withText ? Math.round(lengthSum / withText) : 0);
  Logger.log('===== 人ごと（投稿数 / 最初 / 最後） =====');
  sortDesc(senders, 'count').forEach((k) => Logger.log('%s\t%s件\t%s\t%s', k, senders[k].count, senders[k].first, senders[k].last));
  Logger.log('===== 曜日 =====');
  Logger.log('日月火水木金土'.split('').map((d) => d + ':' + (weekdays[d] || 0)).join('  '));
  Logger.log('===== 時間帯 =====');
  Logger.log(Object.keys(hours).sort().map((h) => h + ':' + hours[h]).join('  '));
  Logger.log('===== よく使われる見出し（使われた投稿数） =====');
  sortDesc(heads).slice(0, 40).forEach((k) => Logger.log('%s\t%s', k, heads[k]));
  Logger.log('===== 最近の投稿の例（新しい順に%s件） =====', SAMPLE);
  all.slice(-SAMPLE).reverse().forEach((p) => {
    const body = p.text.replace(/\n/g, ' ⏎ ');
    Logger.log('%s %s %s\n%s', p.day, p.hm, p.who, body.length > SAMPLE_LEN ? body.slice(0, SAMPLE_LEN) + '…' : body);
  });
}
