// ============================================================================
// ファイル: server_llm_export.gs（「来週の打ち手」「今週の振り返り」を別タブへ書き出す）
// ============================================================================
// 【変更点】
//  ・同じ人・同じ週でも「チームが違えば」別の行として出すようにした（SMBCの回答が他チームに上書きされていた対策）
//  ・種別やチーム名の表記ゆれ（全角・スペース・大文字）を吸収するようにした
//  ・フォームを送信したらすぐ書き出す（onFormSubmit）。念のため1時間ごとの更新も残す
//  ・診断用の関数 diagnoseLlmExportTeam を追加
//
// 【使い方】
//   1. setupLlmExportTrigger を1回実行（フォーム送信トリガー＋1時間ごとの予備トリガーを作り直し、すぐ1回書き出す）
//   2. SMBCが出ないときは diagnoseLlmExportTeam を実行 → ログでどこで落ちているか確認
//   3. 手動で更新：exportNextActionsToSheet
//   4. 出力先確認：checkLlmExportSheet
//
// 【フォームが別のスプシにつながっている場合】
//   スクリプトプロパティ ACTIVITY_FORM_ID にGoogleフォームのIDを入れてから setupLlmExportTrigger を実行
// ============================================================================

const LLM_EXPORT_SHEET_NAME = "LLM連携";
const LLM_EXPORT_SPREADSHEET_PROPERTY = "LLM_EXPORT_SPREADSHEET_ID";
const LLM_EXPORT_FORM_ID_PROPERTY = "ACTIVITY_FORM_ID";
const LLM_EXPORT_HEADERS = ["回答日時", "報告対象週開始日", "回答者", "チャネルキー", "今週の振り返り", "来週の打ち手"];
const LLM_EXPORT_TARGET_TYPE = "来週の打ち手";

const LLM_EXPORT_EXCLUDED_ACCOUNT_IDS = ["riko-kuriyama", "natsumi-oshidani"];
const LLM_EXPORT_EXCLUDED_NAMES = ["栗山りこ", "押谷菜摘"];

// 表記ゆれ吸収：全角→半角、スペース除去、小文字化
function normalizeLlmKey_(value) {
  return String(value == null ? "" : value).normalize("NFKC").replace(/[\s\u3000]+/g, "").toLowerCase();
}

function isLlmExportExcluded_(accountId, name) {
  const compactName = String(name || "").replace(/[\s\u3000]+/g, "");
  return LLM_EXPORT_EXCLUDED_ACCOUNT_IDS.indexOf(String(accountId || "").toLowerCase()) >= 0 ||
    LLM_EXPORT_EXCLUDED_NAMES.indexOf(compactName) >= 0;
}

function getLlmExportSheet_() {
  const id = String(PropertiesService.getScriptProperties().getProperty(LLM_EXPORT_SPREADSHEET_PROPERTY) || "").trim();
  const ss = id ? SpreadsheetApp.openById(id) : getSS_();
  let sheet = ss.getSheetByName(LLM_EXPORT_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(LLM_EXPORT_SHEET_NAME);
  sheet.getRange(1, 1, 1, LLM_EXPORT_HEADERS.length).setValues([LLM_EXPORT_HEADERS]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  return sheet;
}

// 現行シート＋アーカイブ＋SMBCシートの全行を読む
function readAllActivityRowsForLlm_() {
  const ss = getSS_();
  const sheet = ensureActivityDataSheet_(ss);
  const readWidth = Math.max(AC.nextAction, AC.weeklyReview, AC.plannedDetail, AC.team, AC.type,
    AC.email, AC.name, AC.answeredAt, AC.weekStart) + 1;
  let rows = [];
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) rows = sheet.getRange(2, 1, lastRow - 1, readWidth).getValues();
  readArchivedActivityRows_(ss).forEach(function(row) { rows.push(row); });
  readSmbcSourceRows_(readWidth).forEach(function(row) { rows.push(row); });
  return rows;
}

// 1行を判定。出せる行なら item を、出せないなら理由（reason）を返す
function evaluateLlmRow_(row, timezone) {
  if (normalizeLlmKey_(row[AC.type]) !== normalizeLlmKey_(LLM_EXPORT_TARGET_TYPE)) return { reason: "種別が対象外" };
  const text = String(row[AC.nextAction] || row[AC.plannedDetail] || "").trim();
  if (!text) return { reason: "打ち手が空" };
  const answeredAt = toValidDate_(row[AC.answeredAt]);
  const weekStart = toValidDate_(row[AC.weekStart]);
  if (!answeredAt || !weekStart) return { reason: "日付が読めない" };
  const mailId = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
  if (isLlmExportExcluded_(mailId, row[AC.name])) return { reason: "除外ユーザー" };

  const accountId = mailId || String(row[AC.name] || "").trim();
  const channelKey = normalizeLlmKey_(row[AC.team]);
  const ws = getWeekStart_(weekStart);
  const weekKey = Utilities.formatDate(ws, timezone, "yyyy-MM-dd");
  return {
    key: accountId + "|" + weekKey + "|" + channelKey,   // ← チームもキーに含める
    item: {
      answeredAt: answeredAt,
      weekStart: ws,
      name: String(row[AC.name] || "").trim(),
      channelKey: channelKey,
      weeklyReview: String(row[AC.weeklyReview] || "").trim(),
      text: text
    }
  };
}

function collectNextActionRows_() {
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  const latest = {};
  readAllActivityRowsForLlm_().forEach(function(row) {
    const r = evaluateLlmRow_(row, timezone);
    if (!r.item) return;
    if (!latest[r.key] || latest[r.key].answeredAt.getTime() <= r.item.answeredAt.getTime()) {
      latest[r.key] = r.item;
    }
  });
  return Object.keys(latest)
    .map(function(k) { return latest[k]; })
    .sort(function(a, b) { return b.answeredAt.getTime() - a.answeredAt.getTime(); });
}

// ============================================================================
// SMBCのスプレッドシート（読み込み元）
// ============================================================================
const SMBC_SOURCE_SPREADSHEET_ID = "1E8Q4YyDaojsjcEHnM0NvKLfxOO5jo5Eq0f7tuQjpyO0";
const SMBC_SOURCE_SHEET_GID = 923052551;
const SMBC_DEFAULT_CHANNEL_KEY = "smbc";   // 所属チームが空の行に入れるチャネルキー

// 書き出しに使う列（AC の項目名 → SMBCシートの見出し）
const SMBC_SOURCE_COLUMNS = {
  answeredAt:   "回答日時",
  weekStart:    "報告対象週開始日",
  name:         "回答者",
  type:         "活動区分",
  plannedDetail:"提案内容詳細",
  email:        "回答者メール",
  team:         "所属チーム",
  nextAction:   "来週の打ち手",
  weeklyReview: "今週の振り返り"
};

function getSmbcSourceSheet_() {
  const ss = SpreadsheetApp.openById(SMBC_SOURCE_SPREADSHEET_ID);
  const sheet = ss.getSheets().filter(function(s) { return s.getSheetId() === SMBC_SOURCE_SHEET_GID; })[0];
  if (!sheet) throw new Error("SMBCシート: gid=" + SMBC_SOURCE_SHEET_GID + " のタブが見つかりません");
  return sheet;
}

/**
 * SMBCシートの行を、活動報告データ_v2 と同じ並び（AC の位置）に直して返す
 * 見出しが見つからないときはエラーにする（SMBCが抜けたまま書き出さないため）
 */
function readSmbcSourceRows_(readWidth) {
  const sheet = getSmbcSourceSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const header = values[0].map(function(h) { return String(h).trim(); });
  const colIndex = {};
  const missing = [];
  Object.keys(SMBC_SOURCE_COLUMNS).forEach(function(field) {
    const i = header.indexOf(SMBC_SOURCE_COLUMNS[field]);
    if (i < 0) missing.push(SMBC_SOURCE_COLUMNS[field]);
    colIndex[field] = i;
  });
  if (missing.length) throw new Error("SMBCシートに見出しがありません: " + missing.join("、"));

  return values.slice(1).map(function(src) {
    const row = [];
    for (let i = 0; i < readWidth; i++) row.push("");
    Object.keys(colIndex).forEach(function(field) { row[AC[field]] = src[colIndex[field]]; });
    if (!String(row[AC.team] || "").trim()) row[AC.team] = SMBC_DEFAULT_CHANNEL_KEY;
    return row;
  });
}

/**
 * 【確認用】SMBCのスプシの構成をログに出す
 */
function inspectSmbcSource() {
  const sheet = getSmbcSourceSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  console.log("スプシ: " + sheet.getParent().getName() + " / タブ: " + sheet.getName() +
    " / " + lastRow + "行 × " + lastCol + "列");
  if (lastRow < 1 || lastCol < 1) return;
  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const header = values[0];
  for (let c = 0; c < lastCol; c++) {
    let filled = 0;
    for (let r = 1; r < lastRow; r++) if (String(values[r][c]).trim() !== "") filled++;
    console.log("列" + (c + 1) + "「" + header[c] + "」: " + filled + "件");
  }
}
/**
 * 【手動／トリガー】「LLM連携」タブへ全件書き出す
 */
function exportNextActionsToSheet() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return "ほかの処理が実行中のため、今回はスキップしました。";
  try {
    const items = collectNextActionRows_();
    const sheet = getLlmExportSheet_();
    const width = LLM_EXPORT_HEADERS.length;
    const values = items.map(function(item) {
      return [item.answeredAt, item.weekStart, item.name, item.channelKey, item.weeklyReview, item.text];
    });
    if (values.length) {
      sheet.getRange(2, 4, values.length, 3).setNumberFormat("@");
      sheet.getRange(2, 1, values.length, 1).setNumberFormat("yyyy/MM/dd HH:mm");
      sheet.getRange(2, 2, values.length, 1).setNumberFormat("yyyy/MM/dd");
      sheet.getRange(2, 1, values.length, width).setValues(values);
    }
    const lastRow = sheet.getLastRow();
    const extraStart = values.length + 2;
    if (lastRow >= extraStart) sheet.getRange(extraStart, 1, lastRow - extraStart + 1, width).clearContent();
    SpreadsheetApp.flush();

    const message = "「" + LLM_EXPORT_SHEET_NAME + "」へ " + values.length + "件を書き出しました。";
    console.log(message);
    return message;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 【トリガー】フォーム送信時に呼ばれる。活動報告データ_v2への反映を少し待ってから書き出す
 */
function onActivityFormSubmitForLlm(e) {
  Utilities.sleep(5000);   // 他の送信処理が v2 に書き込み終わるのを待つ
  exportNextActionsToSheet();
}

/**
 * 【既存の保存処理から呼ぶ用】v2へ書き込んだ直後に呼べば即時反映（失敗しても保存処理は止めない）
 */
function requestLlmExport_() {
  try { exportNextActionsToSheet(); } catch (err) { console.warn("LLM連携の書き出しに失敗: " + err); }
}

// AI要約の直前に書き出す曜日と時刻（この時刻〜1時間以内のどこかで動く）
const LLM_EXPORT_WEEKLY_DAY = ScriptApp.WeekDay.TUESDAY;
const LLM_EXPORT_WEEKLY_HOUR = 7;   // 7時台。AI要約の時刻より前にしてください

/**
 * 【管理者が1回実行】古いトリガーを片付けて、
 *  ・1時間ごとの自動更新
 *  ・毎週火曜の要約前の更新
 * を作り直し、すぐ1回書き出す
 */
function setupLlmExportTrigger() {
  const handlers = ["exportNextActionsToSheet", "onActivityFormSubmitForLlm", "runScheduledLlmExport"];
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (handlers.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("exportNextActionsToSheet").timeBased().everyHours(1).create();
  ScriptApp.newTrigger("exportNextActionsToSheet").timeBased()
    .onWeekDay(LLM_EXPORT_WEEKLY_DAY).atHour(LLM_EXPORT_WEEKLY_HOUR).create();
  return exportNextActionsToSheet();
}
/**
 * 【診断用】指定チームの行がどこで落ちているかをログに出す（引数なしなら smbc）
 */
function diagnoseLlmExportTeam(teamKey) {
  const target = normalizeLlmKey_(teamKey || "smbc");
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  const rows = readAllActivityRowsForLlm_();
  const teamValues = {}, typeValues = {}, reasons = {}, samples = [];
  let matched = 0, passed = 0;

  rows.forEach(function(row) {
    const rawTeam = String(row[AC.team]);
    teamValues[JSON.stringify(rawTeam)] = (teamValues[JSON.stringify(rawTeam)] || 0) + 1;
    if (normalizeLlmKey_(rawTeam).indexOf(target) < 0) return;
    matched++;
    typeValues[JSON.stringify(String(row[AC.type]))] = (typeValues[JSON.stringify(String(row[AC.type]))] || 0) + 1;
    const r = evaluateLlmRow_(row, timezone);
    if (r.item) passed++; else reasons[r.reason] = (reasons[r.reason] || 0) + 1;
    if (samples.length < 3) samples.push(row);
  });

  const exported = collectNextActionRows_().filter(function(i) { return i.channelKey === target; }).length;
  console.log("全行数: " + rows.length);
  console.log("チーム列の値の一覧: " + JSON.stringify(teamValues));
  console.log("『" + target + "』を含む行: " + matched);
  console.log("その行の種別の値: " + JSON.stringify(typeValues));
  console.log("落ちた理由: " + JSON.stringify(reasons));
  console.log("条件を通った行: " + passed + " / 最終的に出力される件数: " + exported);
  console.log("サンプル行（最大3件）: " + JSON.stringify(samples));
  console.log("列番号 AC: " + JSON.stringify(AC));
}

function checkLlmExportSheet() {
  const sheet = getLlmExportSheet_();
  const text = "OK：" + sheet.getParent().getName() + " の「" + LLM_EXPORT_SHEET_NAME + "」（" +
    Math.max(0, sheet.getLastRow() - 1) + "行）" + sheet.getParent().getUrl();
  console.log(text);
  return text;
}
