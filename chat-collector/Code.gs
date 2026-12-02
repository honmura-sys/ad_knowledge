/**
 * Googleチャット「営業部」の放映確認画像・動画を共有ドライブへ自動保存するスクリプト
 *
 * 振り分けルール:
 *   - 本文に「DS」か「デジタルサイネージ」と「北口」「南口」がある投稿 → その投稿の添付と、
 *     同じ人が LABEL_WINDOW_MINUTES 分以内に続けて投稿した添付をその場所として保存
 *   - DSの投稿だが場所が分からない画像・動画 → 01_放映確認/_要確認/ に保存（手で振り分け）
 *   - DSと関係ない画像・動画 → 保存しない
 *
 * 保存先: <ROOT_FOLDER>/01_放映確認/2026/12月/北口/2026-12-02_北口_xxxx_1_元のファイル名.jpg
 */

const CONFIG = {
  // チャットスペースの表示名（SPACE_NAME が空のときに名前で探す）
  SPACE_DISPLAY_NAME: '営業部',
  // findSpaces() で調べた 'spaces/XXXXXXXX' を入れると確実です
  SPACE_NAME: 'spaces/AAQAbdJe1Vk',
  // 共有ドライブ「鉄道広告ナレッジ」のフォルダID（URLの folders/ の後ろ）
  ROOT_FOLDER_ID: '1Rispr0o16P6s325AcvFCX0iw6Ecxtf_d',
  // 「北口」と書いてから何分以内の添付をその場所とみなすか
  LABEL_WINDOW_MINUTES: 30,
  // 1回の実行で処理する時間（Apps Scriptの上限6分より短く）
  MAX_RUNTIME_MS: 5 * 60 * 1000,
  TZ: 'Asia/Tokyo',
};

const LOCATIONS = ['北口', '南口'];
const BROADCAST_FOLDER = '01_放映確認';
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

function processMessage_(msg, root, labels, stats) {
  // 全角の「ＤＳ」なども半角にそろえて判定する
  const text = (msg.text || '').normalize('NFKC');
  const sender = (msg.sender && msg.sender.name) || 'unknown';
  const time = new Date(msg.createTime);

  // 放映確認の投稿は「DS」か「デジタルサイネージ」を含む
  const isDS = /DS|サイネージ/.test(text);
  const textLoc = LOCATIONS.find((l) => text.includes(l)) || null;
  if (isDS) {
    labels[sender] = { loc: textLoc, time: time.getTime() };
  } else if (textLoc) {
    delete labels[sender]; // DS以外の北口・南口の話（ポスターなど）に切り替わった
  }

  const media = (msg.attachment || []).filter((a) =>
    /^(image|video)\//.test(a.contentType || ''));
  if (media.length === 0) return;

  // 同じ投稿にDSの記載がなければ、30分以内の直前のDS投稿を引き継ぐ
  let loc = textLoc;
  if (!isDS) {
    const last = labels[sender];
    if (!last || time.getTime() - last.time > CONFIG.LABEL_WINDOW_MINUTES * 60 * 1000) {
      stats.ignored = (stats.ignored || 0) + media.length; // 放映確認ではない画像
      return;
    }
    loc = last.loc;
    last.time = time.getTime(); // 連続投稿中は期限を延長
  }

  const yyyy = Utilities.formatDate(time, CONFIG.TZ, 'yyyy');
  const mm = Utilities.formatDate(time, CONFIG.TZ, 'M') + '月';
  const date = Utilities.formatDate(time, CONFIG.TZ, 'yyyy-MM-dd');
  const folder = loc
    ? getFolderPath_(root, [BROADCAST_FOLDER, yyyy, mm, loc])
    : getFolderPath_(root, [BROADCAST_FOLDER, UNSORTED_FOLDER, `${yyyy}-${Utilities.formatDate(time, CONFIG.TZ, 'MM')}`]);

  const msgId = msg.name.split('/').pop();
  media.forEach((att, i) => {
    const fileName = `${date}_${loc || '場所不明'}_${msgId}_${i + 1}_${att.contentName || 'file'}`;
    const result = saveAttachment_(att, folder, fileName);
    stats[result]++;
  });
}

/** 添付を1件保存する。戻り値: 'saved' | 'skipped' | 'failed' */
function saveAttachment_(att, folder, fileName) {
  if (findLive_(folder.getFilesByName(fileName))) return 'skipped'; // 保存済み

  try {
    if (att.source === 'DRIVE_FILE' && att.driveDataRef) {
      DriveApp.getFileById(att.driveDataRef.driveFileId).makeCopy(fileName, folder);
      return 'saved';
    }
    const resourceName = encodeURIComponent(att.attachmentDataRef.resourceName).replace(/%2F/g, '/');
    const res = UrlFetchApp.fetch(
      `https://chat.googleapis.com/v1/media/${resourceName}?alt=media`,
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) {
      throw new Error(`HTTP ${res.getResponseCode()}: ${res.getContentText().slice(0, 200)}`);
    }
    folder.createFile(res.getBlob().setName(fileName));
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
