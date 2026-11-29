/**
 * Googleドライブ整理アプリ（Google Apps Script）
 *
 * スプレッドシートに書いたルールに沿って、ファイルをフォルダへ振り分けます。
 *
 * 安全のための約束：
 *   - ファイルの削除・ゴミ箱への移動・中身の編集は一切しません。
 *   - するのは「フォルダを作る」「ファイルの置き場所を変える」だけです。
 *   - 先に「プレビュー」で移動予定を確認し、チェックを付けたものだけ移動します。
 *   - 「直前の実行を元に戻す」で、移動したファイルを元の場所へ戻せます。
 */

// ===== シート名 =====
const SHEET = {
  RULES: 'ルール',
  SETTINGS: '設定',
  PREVIEW: 'プレビュー',
  LOG: 'ログ',
};

// ===== 条件の種類 =====
const COND = {
  NAME: 'ファイル名に含む',
  CONTENT: '中身に含む',
  TYPE: 'ファイルの種類',
  EXT: '拡張子',
};

// 「ファイルの種類」で使える言葉 → MIMEタイプの判定
const TYPE_MATCHERS = {
  'PDF': (m) => m === 'application/pdf',
  '画像': (m) => m.indexOf('image/') === 0,
  '写真': (m) => m.indexOf('image/') === 0,
  '動画': (m) => m.indexOf('video/') === 0,
  '音声': (m) => m.indexOf('audio/') === 0,
  'ドキュメント': (m) => m === MimeType.GOOGLE_DOCS,
  'スプレッドシート': (m) => m === MimeType.GOOGLE_SHEETS,
  'スライド': (m) => m === MimeType.GOOGLE_SLIDES,
  'フォーム': (m) => m === MimeType.GOOGLE_FORMS,
  'Word': (m) => m === 'application/msword' ||
    m === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'Excel': (m) => m === 'application/vnd.ms-excel' ||
    m === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  'PowerPoint': (m) => m === 'application/vnd.ms-powerpoint' ||
    m === 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  'テキスト': (m) => m.indexOf('text/') === 0,
  'ZIP': (m) => m === 'application/zip' || m === 'application/x-zip-compressed',
};

// プレビューシートの列（1始まり）
const PV = { CHECK: 1, NAME: 2, TYPE: 3, FROM: 4, TO: 5, RULE: 6, STATUS: 7, ID: 8, URL: 9 };
const PV_HEADERS = ['移動する', 'ファイル名', 'ファイルの種類', '今の場所', '移動先', '当てはまったルール', '状態', 'ファイルID', 'リンク'];

// ログシートの列（1始まり）
const LG = { RUN: 1, TIME: 2, NAME: 3, FROM: 4, TO: 5, RESULT: 6, ID: 7, FROM_ID: 8 };
const LG_HEADERS = ['実行番号', '日時', 'ファイル名', '移動前の場所', '移動後の場所', '結果', 'ファイルID', '移動前フォルダID'];

const STATUS_DONE = '移動済み';
const TIME_LIMIT_MS = 5 * 60 * 1000; // Apps Scriptの実行上限（6分）より少し手前で止める
const MAX_SCAN = 5000;               // 1回に調べるファイル数の上限

// =====================================================================
// メニュー
// =====================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📁 ドライブ整理')
    .addItem('① 初期設定（最初に1回）', 'setup')
    .addSeparator()
    .addItem('② プレビュー（移動はしません）', 'preview')
    .addItem('③ チェックしたファイルを移動', 'executeMoves')
    .addSeparator()
    .addItem('直前の実行を元に戻す', 'undoLastRun')
    .addSeparator()
    .addItem('毎日の自動整理をオンにする', 'enableDailyTrigger')
    .addItem('毎日の自動整理をオフにする', 'disableDailyTrigger')
    .addToUi();
}

// =====================================================================
// ① 初期設定
// =====================================================================

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // --- ルールシート ---
  let rules = ss.getSheetByName(SHEET.RULES);
  if (!rules) {
    rules = ss.insertSheet(SHEET.RULES, 0);
    rules.getRange(1, 1, 1, 5).setValues([['有効', '条件の種類', 'キーワード（「,」区切りでどれか1つに当てはまればOK）', '移動先フォルダ（「/」で階層）', 'メモ']]);
    const examples = [
      [true, COND.NAME, '請求書, invoice', '経理/請求書', 'ファイル名で判定'],
      [true, COND.NAME, '領収書, レシート, receipt', '経理/領収書', ''],
      [true, COND.CONTENT, '見積書, 御見積', '経理/見積書', '本文に書かれた言葉で判定（PDFも可）'],
      [true, COND.NAME, '議事録, ミーティング, meeting', '仕事/議事録', ''],
      [true, COND.TYPE, '画像', 'メディア/画像', '使える言葉：PDF, 画像, 動画, 音声, ドキュメント, スプレッドシート, スライド, Word, Excel, PowerPoint, テキスト, ZIP'],
      [true, COND.TYPE, '動画', 'メディア/動画', ''],
      [false, COND.EXT, 'zip, rar, 7z', 'アーカイブ', '使うときは「有効」にチェック'],
    ];
    rules.getRange(2, 1, examples.length, 5).setValues(examples);
    styleHeader_(rules, 5);
    rules.getRange('A2:A200').insertCheckboxes();
    rules.getRange('B2:B200').setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList([COND.NAME, COND.CONTENT, COND.TYPE, COND.EXT], true)
        .build());
    rules.setColumnWidth(1, 50);
    rules.setColumnWidth(2, 130);
    rules.setColumnWidth(3, 320);
    rules.setColumnWidth(4, 220);
    rules.setColumnWidth(5, 420);
  }

  // --- 設定シート ---
  let settings = ss.getSheetByName(SHEET.SETTINGS);
  if (!settings) {
    settings = ss.insertSheet(SHEET.SETTINGS);
    settings.getRange(1, 1, 5, 3).setValues([
      ['項目', '値', '説明'],
      ['整理するフォルダ', '', 'フォルダのURLかIDを貼り付け。空欄なら「マイドライブ」の一番上'],
      ['サブフォルダの中も調べる', false, 'チェックすると、フォルダの中のフォルダも調べます'],
      ['整理先の親フォルダ', '', 'ここに移動先フォルダを作ります。空欄なら「整理するフォルダ」と同じ'],
      ['1回で移動する最大件数', 300, '多すぎると時間切れになるため。残りはもう一度実行すれば続きから移動します'],
    ]);
    settings.getRange('B3').insertCheckboxes();
    styleHeader_(settings, 3);
    settings.setColumnWidth(1, 200);
    settings.setColumnWidth(2, 380);
    settings.setColumnWidth(3, 520);
  }

  // --- プレビュー・ログシート ---
  ensureSheet_(ss, SHEET.PREVIEW, PV_HEADERS);
  ensureSheet_(ss, SHEET.LOG, LG_HEADERS);

  ss.setActiveSheet(rules);
  SpreadsheetApp.getUi().alert(
    '初期設定が終わりました',
    '「ルール」シートに例を入れてあります。自分用に書き換えてから、\nメニュー「📁 ドライブ整理」→「② プレビュー」を押してください。\n\n（このアプリはファイルを削除・編集しません）',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

// =====================================================================
// ② プレビュー（移動はしない）
// =====================================================================

function preview() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const result = buildPlan_();

  const sheet = ensureSheet_(ss, SHEET.PREVIEW, PV_HEADERS);
  clearBody_(sheet);

  if (result.plan.length > 0) {
    const rows = result.plan.map((p) => {
      const row = [];
      row[PV.CHECK - 1] = true;
      row[PV.NAME - 1] = p.name;
      row[PV.TYPE - 1] = p.mime;
      row[PV.FROM - 1] = p.fromName;
      row[PV.TO - 1] = p.destPath;
      row[PV.RULE - 1] = p.ruleLabel;
      row[PV.STATUS - 1] = '未実行';
      row[PV.ID - 1] = p.id;
      row[PV.URL - 1] = p.url;
      return row;
    });
    sheet.getRange(2, 1, rows.length, PV_HEADERS.length).setValues(rows);
    sheet.getRange(2, PV.CHECK, rows.length, 1).insertCheckboxes();
    sheet.getRange(2, PV.CHECK, rows.length, 1).setValues(rows.map(() => [true]));
  }
  ss.setActiveSheet(sheet);

  let msg = '移動の候補：' + result.plan.length + '件\n' +
    'どのルールにも当てはまらない：' + result.unmatched + '件（そのままにします）\n' +
    '調べたファイル：' + result.scanned + '件';
  if (result.truncated) msg += '\n\n※ファイルが多いため途中までしか調べていません。移動したあと、もう一度プレビューしてください。';
  msg += '\n\n移動したくないファイルは「移動する」のチェックを外してから、\n「③ チェックしたファイルを移動」を押してください。';
  SpreadsheetApp.getUi().alert('プレビュー結果（まだ何も移動していません）', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

// =====================================================================
// ③ チェックしたファイルを移動
// =====================================================================

function executeMoves() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET.PREVIEW);
  if (!sheet || sheet.getLastRow() < 2) {
    ui.alert('先に「② プレビュー」を実行してください。');
    return;
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, PV_HEADERS.length).getValues();
  const targets = [];
  data.forEach((row, i) => {
    if (row[PV.CHECK - 1] === true && row[PV.STATUS - 1] !== STATUS_DONE && row[PV.ID - 1]) {
      targets.push({ rowIndex: i + 2, id: row[PV.ID - 1], name: row[PV.NAME - 1], destPath: row[PV.TO - 1] });
    }
  });
  if (targets.length === 0) {
    ui.alert('移動するファイルがありません（チェックが付いていて、まだ移動していないものが対象です）。');
    return;
  }

  const answer = ui.alert('確認',
    targets.length + '件のファイルを移動します。\n（削除や編集はしません。あとで「直前の実行を元に戻す」もできます）\n\n実行しますか？',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;

  const settings = getSettings_();
  const summary = moveFiles_(targets, settings, (t, status) => {
    sheet.getRange(t.rowIndex, PV.STATUS).setValue(status);
  });

  let msg = '移動できた：' + summary.ok + '件\n移動できなかった：' + summary.failed + '件';
  if (summary.remaining > 0) {
    msg += '\nまだ残っている：' + summary.remaining + '件\n\n時間や件数の上限で止めました。もう一度「③」を押すと続きから移動します。';
  }
  if (summary.failed > 0) msg += '\n\n移動できなかった理由は「プレビュー」シートの「状態」列に出ています。';
  ui.alert('移動が終わりました', msg, ui.ButtonSet.OK);
}

// =====================================================================
// 元に戻す
// =====================================================================

function undoLastRun() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = ss.getSheetByName(SHEET.LOG);
  if (!log || log.getLastRow() < 2) {
    ui.alert('元に戻せる記録がありません。');
    return;
  }
  const data = log.getRange(2, 1, log.getLastRow() - 1, LG_HEADERS.length).getValues();

  // 一番新しい「移動」の実行番号を探す（「元に戻す」の記録は除く）
  let lastRun = null;
  for (let i = data.length - 1; i >= 0; i--) {
    const run = String(data[i][LG.RUN - 1]);
    if (run && run.indexOf('戻す-') !== 0 && data[i][LG.RESULT - 1] === '成功') { lastRun = run; break; }
  }
  if (!lastRun) {
    ui.alert('元に戻せる記録がありません。');
    return;
  }
  const rows = data.filter((r) => String(r[LG.RUN - 1]) === lastRun && r[LG.RESULT - 1] === '成功');

  const answer = ui.alert('確認',
    '実行番号「' + lastRun + '」で移動した ' + rows.length + '件を、元の場所へ戻します。\nよろしいですか？',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;

  const undoRun = '戻す-' + lastRun;
  const start = Date.now();
  let ok = 0, failed = 0;
  const logRows = [];
  for (const r of rows) {
    if (Date.now() - start > TIME_LIMIT_MS) break;
    let result;
    try {
      const file = DriveApp.getFileById(r[LG.ID - 1]);
      const back = DriveApp.getFolderById(r[LG.FROM_ID - 1]);
      file.moveTo(back);
      result = '成功';
      ok++;
    } catch (e) {
      result = 'エラー：' + e.message;
      failed++;
    }
    logRows.push([undoRun, new Date(), r[LG.NAME - 1], r[LG.TO - 1], r[LG.FROM - 1], result, r[LG.ID - 1], '']);
  }
  appendLog_(logRows);

  // 戻した実行は、次回の「元に戻す」の対象から外す
  data.forEach((r, i) => {
    if (String(r[LG.RUN - 1]) === lastRun && r[LG.RESULT - 1] === '成功') {
      log.getRange(i + 2, LG.RESULT).setValue('成功（元に戻し済み）');
    }
  });

  ui.alert('元に戻しました', '戻せた：' + ok + '件\n戻せなかった：' + failed + '件', ui.ButtonSet.OK);
}

// =====================================================================
// 毎日の自動整理（プレビューを省いて、ルールに合うものをそのまま移動）
// =====================================================================

function enableDailyTrigger() {
  disableDailyTrigger_(true);
  ScriptApp.newTrigger('autoOrganize').timeBased().everyDays(1).atHour(3).create();
  SpreadsheetApp.getUi().alert('毎日 午前3時ごろ に自動で整理するようにしました。\n移動した記録は「ログ」シートに残ります。');
}

function disableDailyTrigger() {
  disableDailyTrigger_(false);
}

function disableDailyTrigger_(silent) {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'autoOrganize')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  if (!silent) SpreadsheetApp.getUi().alert('毎日の自動整理をオフにしました。');
}

function autoOrganize() {
  const result = buildPlan_();
  const targets = result.plan.map((p) => ({ id: p.id, name: p.name, destPath: p.destPath }));
  if (targets.length > 0) moveFiles_(targets, getSettings_(), null);
}

// =====================================================================
// 中身の処理
// =====================================================================

/** ルールに沿って「どのファイルをどこへ移すか」の計画を作る（何も変更しない） */
function buildPlan_() {
  const settings = getSettings_();
  const rules = getRules_();
  if (rules.length === 0) throw new Error('「ルール」シートに有効なルールがありません。');

  const start = Date.now();
  const selfId = SpreadsheetApp.getActiveSpreadsheet().getId();

  // 調べるファイルを集める
  const files = [];
  let truncated = false;
  const walk = (folder) => {
    const it = folder.getFiles();
    while (it.hasNext()) {
      if (files.length >= MAX_SCAN || Date.now() - start > TIME_LIMIT_MS / 2) { truncated = true; return; }
      const f = it.next();
      if (f.getId() === selfId) continue; // このスプレッドシート自身は動かさない
      files.push({ file: f, folder: folder });
    }
    if (settings.recursive) {
      const sub = folder.getFolders();
      while (sub.hasNext() && !truncated) walk(sub.next());
    }
  };
  walk(settings.sourceFolder);

  // 「中身に含む」ルールは、Googleドライブの全文検索で当てはまるファイルIDを先に集める
  rules.forEach((rule) => {
    if (rule.type !== COND.CONTENT) return;
    rule.contentIds = {};
    rule.keywords.forEach((kw) => {
      const q = "fullText contains '" + kw.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "' and trashed = false";
      const it = DriveApp.searchFiles(q);
      let n = 0;
      while (it.hasNext() && n < 5000) { rule.contentIds[it.next().getId()] = true; n++; }
    });
  });

  const folderCache = {};
  const plan = [];
  let unmatched = 0;
  files.forEach(({ file, folder }) => {
    const rule = rules.find((r) => matches_(r, file));
    if (!rule) { unmatched++; return; }

    // すでに移動先フォルダにあるファイルは候補にしない
    const dest = resolveFolderPath_(settings.destRoot, rule.dest, false, folderCache);
    if (dest && dest.getId() === folder.getId()) return;

    plan.push({
      id: file.getId(),
      name: file.getName(),
      mime: describeMime_(file.getMimeType()),
      fromName: folder.getName(),
      destPath: rule.dest,
      ruleLabel: rule.type + '：' + rule.keywords.join(', '),
      url: file.getUrl(),
    });
  });

  return { plan: plan, unmatched: unmatched, scanned: files.length, truncated: truncated };
}

/** ファイルを移動して、結果をログに書く */
function moveFiles_(targets, settings, onStatus) {
  const runId = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  const start = Date.now();
  const folderCache = {};
  const logRows = [];
  let ok = 0, failed = 0, processed = 0;

  for (const t of targets) {
    if (processed >= settings.maxMoves || Date.now() - start > TIME_LIMIT_MS) break;
    processed++;
    let status, fromName = '', fromId = '', toName = t.destPath;
    try {
      const file = DriveApp.getFileById(t.id);
      const parents = file.getParents();
      if (parents.hasNext()) {
        const p = parents.next();
        fromName = p.getName();
        fromId = p.getId();
      }
      const dest = resolveFolderPath_(settings.destRoot, t.destPath, true, folderCache);
      if (dest.getId() === fromId) {
        status = STATUS_DONE;
      } else {
        file.moveTo(dest); // 置き場所を変えるだけ（削除・編集はしない）
        status = STATUS_DONE;
        ok++;
        logRows.push([runId, new Date(), t.name, fromName, toName, '成功', t.id, fromId]);
      }
    } catch (e) {
      status = 'エラー：' + e.message;
      failed++;
      logRows.push([runId, new Date(), t.name, fromName, toName, status, t.id, fromId]);
    }
    if (onStatus) onStatus(t, status);
  }
  appendLog_(logRows);
  return { ok: ok, failed: failed, remaining: targets.length - processed };
}

/** ルールにファイルが当てはまるか */
function matches_(rule, file) {
  const name = file.getName().toLowerCase();
  switch (rule.type) {
    case COND.NAME:
      return rule.keywords.some((k) => name.indexOf(k.toLowerCase()) !== -1);
    case COND.CONTENT:
      return !!rule.contentIds[file.getId()];
    case COND.TYPE: {
      const mime = file.getMimeType();
      return rule.keywords.some((k) => {
        const fn = TYPE_MATCHERS[k] || TYPE_MATCHERS[k.toUpperCase()];
        return fn ? fn(mime) : false;
      });
    }
    case COND.EXT: {
      const dot = name.lastIndexOf('.');
      if (dot === -1) return false;
      const ext = name.substring(dot + 1);
      return rule.keywords.some((k) => k.toLowerCase().replace(/^\./, '') === ext);
    }
    default:
      return false;
  }
}

/** 「経理/請求書」のようなパスからフォルダを探す。create=true なら無いフォルダを作る */
function resolveFolderPath_(root, path, create, cache) {
  const key = root.getId() + '|' + path;
  if (cache[key]) return cache[key];
  let current = root;
  const parts = String(path).split('/').map((s) => s.trim()).filter((s) => s);
  for (const part of parts) {
    const it = current.getFoldersByName(part);
    if (it.hasNext()) {
      current = it.next();
    } else if (create) {
      current = current.createFolder(part);
    } else {
      return null;
    }
  }
  cache[key] = current;
  return current;
}

// =====================================================================
// シートの読み書き
// =====================================================================

function getRules_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.RULES);
  if (!sheet) throw new Error('「ルール」シートがありません。先に「① 初期設定」を実行してください。');
  if (sheet.getLastRow() < 2) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  return data
    .filter((r) => r[0] === true && r[1] && r[2] && r[3])
    .map((r) => ({
      type: String(r[1]).trim(),
      keywords: String(r[2]).split(/[,、，]/).map((s) => s.trim()).filter((s) => s),
      dest: String(r[3]).trim(),
    }));
}

function getSettings_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.SETTINGS);
  if (!sheet) throw new Error('「設定」シートがありません。先に「① 初期設定」を実行してください。');
  const v = sheet.getRange('B2:B5').getValues().map((r) => r[0]);
  const source = v[0] ? DriveApp.getFolderById(extractId_(v[0])) : DriveApp.getRootFolder();
  const destRoot = v[2] ? DriveApp.getFolderById(extractId_(v[2])) : source;
  const max = parseInt(v[3], 10);
  return {
    sourceFolder: source,
    recursive: v[1] === true,
    destRoot: destRoot,
    maxMoves: max > 0 ? max : 300,
  };
}

/** フォルダのURLまたはIDからIDを取り出す */
function extractId_(value) {
  const s = String(value).trim();
  const m = s.match(/folders\/([A-Za-z0-9_-]+)/) || s.match(/[?&]id=([A-Za-z0-9_-]+)/);
  return m ? m[1] : s;
}

function describeMime_(mime) {
  for (const label of Object.keys(TYPE_MATCHERS)) {
    if (label === '写真') continue;
    if (TYPE_MATCHERS[label](mime)) return label;
  }
  return mime;
}

function appendLog_(rows) {
  if (rows.length === 0) return;
  const sheet = ensureSheet_(SpreadsheetApp.getActiveSpreadsheet(), SHEET.LOG, LG_HEADERS);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, LG_HEADERS.length).setValues(rows);
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeader_(sheet, headers.length);
  }
  return sheet;
}

function clearBody_(sheet) {
  const last = sheet.getLastRow();
  if (last >= 2) {
    const range = sheet.getRange(2, 1, last - 1, sheet.getMaxColumns());
    range.clearContent();
    range.clearDataValidations();
  }
}

function styleHeader_(sheet, cols) {
  sheet.getRange(1, 1, 1, cols).setFontWeight('bold').setBackground('#e8f0fe');
  sheet.setFrozenRows(1);
}
