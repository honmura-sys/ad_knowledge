/**
 * 社内ポータル（ウェブアプリ）
 *   放映確認・資料・作業報告を1画面で見られるようにする。
 *   「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」で公開する。
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('PortalPage')
    .setTitle('鉄道広告ナレッジ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 画面に表示するデータをまとめて返す */
function getPortalData() {
  const root = DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);
  const fmt = (d) => Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd');
  const sub = (folder, name) => (folder ? findLive_(folder.getFoldersByName(name)) : null);
  const children = (folder) => {
    const out = [];
    if (!folder) return out;
    const it = folder.getFolders();
    while (it.hasNext()) {
      const f = it.next();
      if (!f.isTrashed()) out.push(f);
    }
    return out;
  };
  const files = (folder) => {
    const out = [];
    const it = folder.getFiles();
    while (it.hasNext()) {
      const f = it.next();
      if (f.isTrashed()) continue;
      out.push({
        id: f.getId(), name: f.getName(), url: f.getUrl(), date: fmt(f.getDateCreated()),
        video: /^video\//.test(f.getMimeType()), desc: f.getDescription() || '',
      });
    }
    return out.sort((a, b) => (a.name < b.name ? -1 : 1));
  };

  // 放映確認：01_放映確認/福山駅_DS/2026/12月/北口
  const ds = sub(sub(root, BROADCAST_FOLDER), DS_FOLDER);
  const months = [];
  children(ds).filter((y) => /^\d{4}$/.test(y.getName())).forEach((y) => {
    children(y).forEach((m) => {
      const mm = parseInt(m.getName(), 10);
      if (!mm) return;
      const entry = {
        key: `${y.getName()}-${('0' + mm).slice(-2)}`, label: `${y.getName()}年${mm}月`, url: m.getUrl(), locs: {},
      };
      children(m).forEach((l) => { entry.locs[l.getName()] = files(l); });
      months.push(entry);
    });
  });
  months.sort((a, b) => (a.key < b.key ? 1 : -1));
  const unsorted = sub(ds, UNSORTED_FOLDER);

  // 作業報告：02_作業報告/東福山駅/2026/
  const workRoot = sub(root, WORK_FOLDER);
  const work = [];
  children(workRoot).forEach((st) => {
    children(st).forEach((y) => files(y).forEach((f) => work.push(Object.assign(f, { station: st.getName() }))));
  });
  work.sort((a, b) => (a.name < b.name ? 1 : -1)); // ファイル名の先頭が日付なので新しい順

  // 資料：資料一覧（自動更新）
  const sheet = getDocLog_(root);
  const docs = [];
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, DOC_LOG_HEADER.length).getValues().forEach((r) => {
      if (!r[5]) return;
      docs.push({
        date: r[0] instanceof Date ? fmt(r[0]) : String(r[0]).slice(0, 10),
        kind: String(r[1]), station: String(r[2]), group: String(r[3]), status: String(r[4]),
        name: String(r[5]), text: String(r[6]), url: String(r[7]), source: String(r[8] || ''),
      });
    });
  }
  docs.sort((a, b) => (a.date < b.date ? 1 : -1));

  const folders = [['放映確認（福山駅DS）', ds], ['作業報告', workRoot]]
    .concat(DOC_FOLDERS.map((d) => [d.kind, sub(root, d.folder)]))
    .filter((x) => x[1])
    .map((x) => ({ label: x[0], url: x[1].getUrl() }));
  folders.push({ label: '資料一覧（全履歴のスプレッドシート）', url: sheet.getParent().getUrl() });

  // サムネイルを返してよいファイルを覚えておく（ポータルに載っているものだけ）
  const allowed = [];
  months.forEach((m) => Object.keys(m.locs).forEach((k) => m.locs[k].forEach((f) => allowed.push(f.id))));
  work.forEach((f) => allowed.push(f.id));
  CacheService.getScriptCache().put('PORTAL_IDS', allowed.join(','), 6 * 60 * 60);

  return {
    updated: Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd HH:mm'),
    months: months, unsorted: unsorted ? unsorted.getUrl() : '', work: work, docs: docs, folders: folders,
  };
}

/** 画像・動画のサムネイルを返す（見る人のブラウザの設定に左右されないよう、サーバー側で取得） */
function getThumbnails(ids) {
  const allowed = (CacheService.getScriptCache().get('PORTAL_IDS') || '').split(',');
  const out = {};
  ids.filter((id) => allowed.indexOf(id) >= 0).slice(0, 40).forEach((id) => {
    try {
      const blob = DriveApp.getFileById(id).getThumbnail();
      if (blob) out[id] = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
    } catch (e) { /* サムネイルがないファイル */ }
  });
  return out;
}
