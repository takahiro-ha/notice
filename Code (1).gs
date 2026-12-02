/**
 * 売場の連絡帳（Cake.jp 催事・販売代行向けページ）
 *
 * 掲載シート「販売代行ポータル_掲載シート」を開くたびに読み、「公開」にチェックがある行だけを表示する。
 * - 社内メモ列は読み込まない（各タブの見出しの列数までしか読まない）
 * - 見出しが想定と違うときは、列ずれで別の列を出さないように表示を止める
 * - パスワード・料率・下代などを含む行は表示しない（シート側でも赤く表示される）
 *
 * 社外向けの公開: GitHub Pages
 * - publishToGithub() が10分おきに掲載シートを読み、内容が変わったとき（と日付が変わったとき）だけ
 *   GitHub のリポジトリへ index.html / data.json を送る。毎回履歴のない1コミットで置き換えるので、
 *   過去に載せた内容はリポジトリに残らない。
 * - スクリプト プロパティに GITHUB_TOKEN（Contents の読み書きだけを許可したトークン）と
 *   GITHUB_REPO（例: cakejp/uriba-renrakucho）を入れ、setupGithub() を一度実行する。
 */
const SHEET_ID = '1qmvBlEEIwTfpVBYskNNGTxSM8_EtI5PnQeJuoGEZRNk';
const CACHE_SECONDS = 300; // シートを直してからページに出るまで最大5分

const TABS = {
  news: { name: 'お知らせ', cols: ['公開', '掲載日', '重要', 'タイトル', '本文', '対象会場（空欄＝全会場）', '掲載終了日（任意）'] },
  products: { name: '商品', cols: ['公開', '並び順', 'カテゴリ', '商品名', '価格（税込）', '特徴・おすすめポイント', '注意点（アレルギー・お酒など）', '保存方法・賞味期限', '商品ページURL'] },
  events: { name: '催事スケジュール', cols: ['公開', '催事ID', '会場', '区画', '開始日', '終了日', '設営・搬入', '営業時間', '取扱商品（空欄＝通常ラインナップ）', '販売代行への連絡事項'] },
};

// 社外に出してはいけない情報の目印。ここに当たった行は表示しない。
const BLOCK = /パスワード|\bpass(word)?\s*[:：]|初期\s*pass|ログインID|ID\s*[:：]|料率|原価|下代|粗利|スマレジ|れぽこれ/i;

function doGet() {
  const page = HtmlService.createTemplateFromFile('index');
  let data;
  try {
    data = getPortalData();
  } catch (err) {
    console.error(err);
    data = { error: true };
  }
  page.boot = JSON.stringify(data).replace(/</g, '\\u003c');
  return page.evaluate()
    .setTitle('売場の連絡帳｜Cake.jp催事')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** ページの「最新にする」ボタンからも呼ばれる。 */
function getPortalData() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('portal');
  if (hit) return JSON.parse(hit);
  const result = buildPortalData(readSheet_(), new Date());
  if (result.blocked.length) console.warn('表示しなかった行:\n' + result.blocked.join('\n'));
  const data = result.data;
  cache.put('portal', JSON.stringify(data), CACHE_SECONDS);
  return data;
}

/** エディタから実行すると、表示しなかった行と件数をログに出す（シートを直したあとの確認用）。 */
function checkPortal() {
  CacheService.getScriptCache().remove('portal');
  const result = buildPortalData(readSheet_(), new Date());
  console.log(`お知らせ ${result.data.news.length}件 / 商品 ${result.data.products.length}件 / 催事 ${result.data.events.length}件`);
  console.log(result.blocked.length ? '表示しなかった行:\n' + result.blocked.join('\n') : '表示を止めた行はありません');
}

function readSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const raw = {};
  Object.keys(TABS).forEach(key => {
    const tab = TABS[key];
    const sh = ss.getSheetByName(tab.name);
    if (!sh) throw new Error('タブがありません: ' + tab.name);
    const head = sh.getRange(1, 1, 1, tab.cols.length).getDisplayValues()[0];
    tab.cols.forEach((col, i) => {
      if (String(head[i]).trim() !== col) {
        throw new Error(`${tab.name}の${i + 1}列目の見出しが「${head[i]}」になっています（想定は「${col}」）`);
      }
    });
    const rows = sh.getLastRow() - 1;
    raw[key] = rows > 0 ? sh.getRange(2, 1, rows, tab.cols.length).getDisplayValues() : [];
  });
  return raw;
}

/** シートの表示値から、ページに出す内容を作る。 */
function buildPortalData(raw, now) {
  const jst = new Date(now.getTime() + 9 * 3600 * 1000).toISOString();
  const today = jst.slice(0, 10);
  const blocked = [];
  const cell = (r, i) => String(r[i] == null ? '' : r[i]).trim();
  const truthy = v => String(v).trim().toUpperCase() === 'TRUE';
  const pdate = v => {
    v = String(v || '').trim();
    if (!v) return null;
    const m = v.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
    if (!m) throw new Error(`日付として読めません: ${v}`);
    return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  };
  const guard = (tab, rowNo, texts) => {
    for (const t of texts) {
      const m = t && String(t).match(BLOCK);
      if (m) {
        blocked.push(`${tab} ${rowNo}行目: 「${m[0]}」を含むため表示していません`);
        return false;
      }
    }
    return true;
  };

  const news = [];
  (raw.news || []).forEach((r, i) => {
    const rowNo = i + 2;
    if (!truthy(cell(r, 0)) || !cell(r, 3)) return;
    let d, end;
    try { d = pdate(cell(r, 1)); end = pdate(cell(r, 6)); } catch (e) { blocked.push(`お知らせ ${rowNo}行目: ${e.message}`); return; }
    if (!d || d > today || (end && end < today)) return;
    const t = [cell(r, 3), cell(r, 4), cell(r, 5)];
    if (!guard('お知らせ', rowNo, t)) return;
    news.push({ date: d, important: truthy(cell(r, 2)), title: t[0], body: t[1], target: t[2] });
  });
  news.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));

  const products = [];
  (raw.products || []).forEach((r, i) => {
    const rowNo = i + 2;
    if (!truthy(cell(r, 0)) || !cell(r, 3)) return;
    const t = [cell(r, 2), cell(r, 3), cell(r, 5), cell(r, 6), cell(r, 7)];
    if (!guard('商品', rowNo, t)) return;
    const order = parseFloat(cell(r, 1));
    const digits = cell(r, 4).replace(/[^\d]/g, '');
    const url = cell(r, 8);
    products.push({
      order: isNaN(order) ? 9999 : order, category: t[0] || 'その他', name: t[1],
      price: digits ? Number(digits) : null, feature: t[2], caution: t[3], storage: t[4],
      url: url.startsWith('https://') ? url : '',
    });
  });
  products.sort((a, b) => a.order - b.order || a.name.localeCompare(b.name, 'ja'));
  products.forEach(p => delete p.order);

  const events = [];
  (raw.events || []).forEach((r, i) => {
    const rowNo = i + 2;
    if (!truthy(cell(r, 0)) || !cell(r, 2)) return;
    let s, e;
    try { s = pdate(cell(r, 4)); e = pdate(cell(r, 5)); } catch (err) { blocked.push(`催事スケジュール ${rowNo}行目: ${err.message}`); return; }
    if (!s || !e) { blocked.push(`催事スケジュール ${rowNo}行目: 開始日か終了日が空欄です`); return; }
    if (e < today) return;
    const t = [cell(r, 2), cell(r, 3), cell(r, 6), cell(r, 7), cell(r, 8), cell(r, 9)];
    if (!guard('催事スケジュール', rowNo, t)) return;
    events.push({ id: cell(r, 1), venue: t[0], area: t[1], start: s, end: e, setup: t[2], hours: t[3], items: t[4], note: t[5] });
  });
  events.sort((a, b) => (a.start < b.start ? -1 : a.start > b.start ? 1 : a.venue.localeCompare(b.venue, 'ja')));

  return {
    data: { updated: jst.slice(0, 19) + '+09:00', news, products, events },
    blocked,
  };
}

/* ---------------- GitHub Pages への公開 ---------------- */

const GITHUB_BRANCH = 'main';
const ROBOTS_TXT = 'User-agent: *\nDisallow: /\n';

/** 最初に一度だけエディタから実行する。すぐに公開し、10分おきの自動実行を設定する。 */
function setupGithub() {
  githubConfig_(); // 設定漏れがあればここで止まる
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'publishToGithub')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('publishToGithub').timeBased().everyMinutes(10).create();
  PropertiesService.getScriptProperties().deleteProperty('LAST_PUBLISHED');
  const result = publishToGithub();
  console.log('10分おきの自動公開を設定しました。' + result);
}

/** 10分おきに自動実行される。内容が変わったときだけ GitHub に送る。 */
function publishToGithub() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) return '別の更新が実行中のためスキップしました';
  try {
    const props = PropertiesService.getScriptProperties();
    const result = buildPortalData(readSheet_(), new Date()); // 見出しがずれていればここで止まり、前回の公開内容が残る
    if (result.blocked.length) console.warn('表示しなかった行:\n' + result.blocked.join('\n'));
    const data = result.data;
    const body = JSON.stringify({ news: data.news, products: data.products, events: data.events });
    const site = HtmlService.createHtmlOutputFromFile('site').getContent();
    const key = sha256_(data.updated.slice(0, 10) + '\n' + body + '\n' + site);
    if (props.getProperty('LAST_PUBLISHED') === key) return '変更がないため送信しませんでした';

    pushFiles_({
      'index.html': site,
      'data.json': JSON.stringify(data, null, 1),
      'robots.txt': ROBOTS_TXT,
      '.nojekyll': '\n',
    }, `更新 ${data.updated}`);
    props.setProperty('LAST_PUBLISHED', key);
    const msg = `公開しました（お知らせ ${data.news.length}件 / 商品 ${data.products.length}件 / 催事 ${data.events.length}件）`;
    console.log(msg);
    return msg;
  } finally {
    lock.releaseLock();
  }
}

function githubConfig_() {
  const p = PropertiesService.getScriptProperties();
  const token = (p.getProperty('GITHUB_TOKEN') || '').trim();
  const repo = (p.getProperty('GITHUB_REPO') || '').trim().replace(/^https:\/\/github\.com\//, '').replace(/\/$/, '');
  if (!token) throw new Error('スクリプト プロパティに GITHUB_TOKEN がありません');
  if (!/^[\w.-]+\/[\w.-]+$/.test(repo)) throw new Error('スクリプト プロパティの GITHUB_REPO は「持ち主/リポジトリ名」の形で入れてください');
  return { token, repo };
}

/** ファイル一式を、親のない1コミットとして branch に強制的に置き換える（履歴を残さない）。 */
function pushFiles_(files, message) {
  const { repo } = githubConfig_();
  const tree = Object.keys(files).map(path => ({ path, mode: '100644', type: 'blob', content: files[path] }));
  const treeSha = github_('post', `/repos/${repo}/git/trees`, { tree }).sha;
  const commitSha = github_('post', `/repos/${repo}/git/commits`, { message, tree: treeSha, parents: [] }).sha;
  const ref = github_('patch', `/repos/${repo}/git/refs/heads/${GITHUB_BRANCH}`, { sha: commitSha, force: true }, true);
  if (ref === null) github_('post', `/repos/${repo}/git/refs`, { ref: `refs/heads/${GITHUB_BRANCH}`, sha: commitSha });
}

/** GitHub API を呼ぶ。allowMissing のとき 404/422 は null を返す。 */
function github_(method, path, payload, allowMissing) {
  const { token } = githubConfig_();
  const res = UrlFetchApp.fetch('https://api.github.com' + path, {
    method,
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' },
    muteHttpExceptions: true,
  });
  const code = res.getResponseCode();
  if (allowMissing && (code === 404 || code === 422)) return null;
  if (code < 200 || code >= 300) {
    const hint = code === 401 ? '（トークンが無効か期限切れです）' : code === 403 || code === 404 ? '（トークンにこのリポジトリの Contents 書き込み権限があるか確認してください）' : '';
    throw new Error(`GitHub API ${method.toUpperCase()} ${path} が ${code} で失敗しました${hint}: ${res.getContentText().slice(0, 300)}`);
  }
  return JSON.parse(res.getContentText());
}

function sha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
