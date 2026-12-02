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
 *   3. それ以外（名刺など）→ 保存しない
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

  Logger.log('完了: %s', JSON.stringify(stats));
}

/** 投稿文から種類を判定する。戻り値: { cat: 'ds'|'work'|null, loc, station } */
function classify_(text) {
  const loc = LOCATIONS.find((l) => text.includes(l)) || null;
  const st = STATIONS.find((s) => text.includes(s + '駅') || text.includes(s));
  const station = st ? st + '駅' : null;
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

  const media = (msg.attachment || []).filter((a) =>
    /^(image|video)\//.test(a.contentType || ''));
  if (media.length === 0) return;

  // 本文がなければ、30分以内の同じ人の直前の投稿文を引き継ぐ
  const label = labels[sender];
  const fresh = label && time.getTime() - label.time <= CONFIG.LABEL_WINDOW_MINUTES * 60 * 1000;
  if (!fresh || !label.cat) {
    stats.ignored = (stats.ignored || 0) + media.length; // 放映確認・作業報告ではない画像
    return;
  }
  label.time = time.getTime(); // 連続投稿中は期限を延長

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
