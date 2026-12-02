// ============================================================================
// ファイル: server_analytics.gs（データポータル用の「分析_」シートを作る）
// ============================================================================
// 画面や入力には関係しない、データポータル（Looker Studio）用のデータ整形です。
// 「活動報告データ_v2」（1活動＝1行）と「SAL更新履歴」「日次提出状況」を読み、分析しやすい形の「分析_」で始まる8つのシートに作り直します。
// 元のシートは変更しません（読み取り専用）。データポータルは「分析_」のシートに接続してください。
//
// 【読み込まれ方】
//   setupAnalyticsTrigger を1回実行すると、1時間ごとに rebuildAnalyticsSheets が自動で動く。
//   手動で更新したいときは Apps Script エディタで rebuildAnalyticsSheets を実行する。
//
// 【目次】 …「■SECTION 番号」で検索すると、その場所に飛べます
//   1. 設定値 … 会計年度の開始月、分析シート名、共通キー列
//   2. 整形の道具 … 会計年度・四半期・共通キー列・シートへの書き込み
//   3. 分析シートの作成 … rebuildAnalyticsSheets と自動更新の設定
//        - rebuildAnalyticsSheets：分析シート8つを作り直す（トリガーで1時間ごと／手動実行も可）
//        - buildSalTimeline_：SAL更新履歴から「SAL状態履歴」を作る
//        - buildLocationSummary_：拠点×担当者×週の「拠点サマリー」を作る
//        - setupAnalyticsTrigger：1時間ごとの自動更新を設定する（最初に1回だけ実行）
//   4. SAL着地見込みシートの修復 … 一度だけ実行する修復
//        - repairSalSimSheet：SAL着地見込みシートの見出し・表示形式・重複行を直す（1回だけ実行）
//
// 【やりたいこと → 触る場所】
//   分析シートに列を足す ………………………………… SECTION 3 の各シートの見出し配列と、同じ順で push している中身を足す（日付列は analyticsWriteSheet_ に見出し名で渡す）
//   共通キー列を変える ………………………………… SECTION 1 の ANALYTICS_COMMON_HEADERS と SECTION 2 の analyticsCommon_（必ず同じ順にする）
//   SALの状態変化の履歴 ……………………………… SECTION 3 の buildSalTimeline_ → 分析_SAL状態履歴
//   拠点サマリーの集計項目を変える ……………… SECTION 3 の buildLocationSummary_
//   四半期の区切り（会計年度の開始月） ……………… SECTION 1 の ANALYTICS_FY_START_MONTH（7＝7月開始、1＝暦年）
//   「SAL着地見込み」シートが崩れたとき ………… SECTION 4 の repairSalSimSheet を1回実行
//
// 【列名のルール（2026-10-15 に統一。データポータルで同じ意味のデータを同じ名前にそろえるため）】
//  ・全シートの先頭8列は共通キー列（ANALYTICS_COMMON_HEADERS）：
//    氏名／チャネルキー／SF拠点／親組織／活動ID／日付／週開始日／四半期
//    「日付」＝その行の時間軸の基準日（...）。四半期は、この「日付」から決める。...
//   ・人は「氏名」（表示用）。メールアドレス・アカウントIDの列は出さない。
//   ・「SF拠点」は拠点名の文字列。SF取引先ID の列は出さない。
//   ・1行＝1件なので「件数」の列は出さない（データポータルの Record Count を使う）。
//   ・入力項目でなくなった列（創出帯同数・帯同訪問の提案 など）は出さない。
//   ・2026-11-10：分析_活動ログの最後に「勉強会資料URL」（入力を復活）と「管理職の参加」（あり／なし／空）を追加。
//   ・2026-11-12：分析_活動ログの最後に「端末」（スマホ／タブレット／PC）を追加。展示会・セミナーの提案プロダクト・事前の勉強会（きっかけ列）も入る。
//   ・2026-11-17：分析_活動ログ・分析_きっかけ連鎖の最後に「SAL終了理由（分類）」（BANT＋Fit。過去の理由は LOST_REASON_CATEGORY_MAP で読み替え）。
//   ・2026-11-12：ANALYTICS_EXCLUDED_ACCOUNT_IDS に書いたテストメンバーは、すべての分析シートから除く。
//   ・行の並びは「日付」の新しい順（SAL状態履歴は発生日時の新しい順）。
//
// 【作られる6シート】
//   分析_活動ログ             1活動＝1行（帯同・打合せ系・勉強会・インバウンドSAL）
//   分析_提案プロダクト       1プロダクト＝1行（帯同の提案プロダクト／勉強会のテーマを展開）
//   分析_SAL状態履歴          SALの状態が変わるたび1行（時系列の元データ）
//   分析_きっかけ連鎖         帯同1件＝1行（①きっかけ→③結果。サンキー図・階層表用）
//   分析_拠点サマリー         SF拠点×担当者×週で1行（接点数・帯同数・SAL数・停滞・最終接触日。拠点別の量×質を見る用）
//     ※ SAL率は行の率を平均すると狂うので、データポータルの計算フィールドで SUM(帯同SAL数)/SUM(帯同数) を作ること。
//
// 【書き方のルール】
//   「活動報告データ_v2」の列は row[AC.xxx]（AC は server_main.gs の ACTIVITY_DATA_COLUMNS から作られる）で参照する。
//   同じ活動IDの行が複数あるときは、最新の1行だけを使う（再保存・SAL更新で二重計上しない）。
//   AE同席・AE商談・Sync の予定は、どのシートにも出さない（isExcludedScheduleTitle_）。
//
// 【関連ファイル】
//   server_main.gs … 列定義(ACTIVITY_DATA_COLUMNS)と、使っている共通関数(activityKindOf_ / activityTitleOf_ / salStaleDays_ など)
//   00_README.gs … 全体の構成図
// ======================== ここからコード ========================

// ==========================================================================
// ■SECTION 1. 設定値
//   四半期の区切り、作る分析シートの名前、全シート共通のキー列。
// ==========================================================================

// 四半期の区切り。会計年度の開始月（freeeの会計年度は7月開始の想定。暦年Qにしたい場合は 1）。
// 例: 7 → 2026年10月=「FY27」「FY27 Q2」 / 1 → 「2026」「2026 Q4」
const ANALYTICS_FY_START_MONTH = 7;

const ANALYTICS_SHEETS = {
  activity: "分析_活動ログ",
  product: "分析_提案プロダクト",
  salEvents: "分析_SAL状態履歴",
  chain: "分析_きっかけ連鎖",
  location: "分析_拠点サマリー"
};

// 全シートの先頭に置く共通キー列（順番を変えるときは analyticsCommon_ も同じ順に直す）
const ANALYTICS_COMMON_HEADERS = ["氏名", "チャネルキー", "SF拠点", "親組織", "活動ID", "日付", "週開始日", "四半期"];

// 2026-11-12：分析シートに出さないテストメンバー（りこ・なっちゃん）。メールアドレスの「@」より前（アカウントID）を書く
//   例：["taro-yamada", "hanako-suzuki"]。ここに書いた人の活動は、すべての「分析_」シートから除かれる（元のシートはそのまま）
const ANALYTICS_EXCLUDED_ACCOUNT_IDS = [
  "natsumi-oshidani",   // なっちゃん
  "riko-kuriyama"       // りこ
];
function isAnalyticsExcludedMember_(email) {
  const id = String(email || "").trim().toLowerCase().split("@")[0];
  return Boolean(id) && ANALYTICS_EXCLUDED_ACCOUNT_IDS.some(function(x) { return String(x || "").trim().toLowerCase() === id; });
}

// 2026-11-17：SALの終了理由を分類にそろえる（入力画面の「帯同訪問にて終了」の理由を BANT＋Fit に変えたため）。
//   元のシート（活動報告データ_v2）の理由は書き換えず、分析シートの「SAL終了理由（分類）」列で読み替える。
//   ここにない理由（日程調整中→終了の理由など）は、そのまま出す。読み替えを変えたいときは、ここを直す。
const LOST_REASON_CATEGORY_MAP = {
  "予算が合わない": "予算（Budget）",
  "現状特に困っていない": "ニーズ（Needs）",
  "課題に対して改善機能がない": "機能（Fit）",
  "他社導入が確定済み": "ニーズ（Needs）",        // 他社で解決済み＝今は必要がない、とみなす
  "銀行振込のみ": "機能（Fit）",                  // みずほ（MPBを見送った理由）
  "基幹システムとの連動が厳しい": "機能（Fit）"   // みずほ（MPBを見送った理由）
};
function lostReasonCategoryOf_(reason) {
  const text = String(reason || "").trim();
  if (!text) return "";
  if (LOST_REASON_CATEGORY_MAP[text]) return LOST_REASON_CATEGORY_MAP[text];
  return text.indexOf("その他") === 0 ? "その他" : text;
}

// SF拠点が未入力の活動を、拠点サマリーでまとめる名前
const ANALYTICS_NO_LOCATION = "拠点未設定";

// ---------- 親組織（銀行・会社）----------
// チャネルごとの固定の親組織（拠点名に関係なく、このチャネルの活動はこの会社にまとめる）
const PARENT_ORG_BY_CHANNEL = {
  fbj: "FBJ",
  otsuka: "大塚商会"
};

// 別名表：SF拠点にキーワードが含まれていたら、この親組織にまとめる（上から順に判定）
const PARENT_ORG_ALIASES = [
  ["コニカミノルタ", "コニカミノルタ"],
  ["リコージャパン", "リコー"],
  ["パーソル", "パーソル"],
  ["Adecco", "アデコ"],
  ["アルティウスリンク", "KDDI"],
  ["KDDI", "KDDI"],
  ["富士ソフト", "ソフトバンク"]
];

// ==========================================================================
// ■SECTION 2. 整形の道具
//   分析用に値を整える小さな関数と、シートへ書き込む共通処理(analyticsWriteSheet_)。
// ==========================================================================

// ---------- 共通ユーティリティ ----------
function analyticsFiscalYear_(date) {
  if (!date) return "";
  const month = date.getMonth() + 1;
  const year = date.getFullYear();
  const start = ANALYTICS_FY_START_MONTH;
  const fy = start === 1 ? year : (month >= start ? year + 1 : year);
  return start === 1 ? String(fy) : ("FY" + ("0" + (fy % 100)).slice(-2));
}

function analyticsQuarter_(date) {
  if (!date) return "";
  const month = date.getMonth() + 1;
  const start = ANALYTICS_FY_START_MONTH;
  const offset = (month - start + 12) % 12;
  const q = Math.floor(offset / 3) + 1;
  return analyticsFiscalYear_(date) + " Q" + q;
}


function analyticsEmail_(email) {
  return String(email || "").trim().toLowerCase();
}

// 親組織（銀行・会社）を作る。teamKey は活動の「チャネルキー」
//   fbj／otsuka … チャネルで固定
//   それ以外    … SF拠点の文字列から作る（SF拠点が空なら空欄）
function parentOrgOf_(sfName, teamKey) {
  const fixed = PARENT_ORG_BY_CHANNEL[String(teamKey || "").trim().toLowerCase()];
  if (fixed) return fixed;
  let s = String(sfName || "").replace(/[\u200b\u2002\u3000\s]+/g, "");   // 見えない空白・全角スペースを除く
  if (!s) return "";
  for (let i = 0; i < PARENT_ORG_ALIASES.length; i++) {
    if (s.indexOf(PARENT_ORG_ALIASES[i][0]) >= 0) return PARENT_ORG_ALIASES[i][1];
  }
  s = s.split("_")[0];                  // 最初の「_」より前
  s = s.replace(/（[^）]*）$/, "");      // 末尾の（Partner）（代）（顧客紐づけ用）など
  s = s.replace(/^株式会社/, "");        // 先頭の株式会社だけ除く
  return s;
}

// SAL着地見込みの修復（SECTION 4）で使う。分析シートには出さない
function analyticsAccountId_(email) {
  return analyticsEmail_(email).split("@")[0];
}

// 全シート共通のキー列（ANALYTICS_COMMON_HEADERS と同じ順）。date は「その行の時間軸の基準日」、weekStart は月曜
// email は列としては出さない（呼び出し側を変えないため引数だけ残している）
function analyticsCommon_(email, name, teamKey, sfName, activityId, date, weekStart) {
  const base = date || weekStart || null;
  return [
    String(name || "").trim(),
    String(teamKey || "").trim().toLowerCase(),
    String(sfName || "").trim(),
    parentOrgOf_(sfName, teamKey),
    String(activityId || ""),
    date || "",
    weekStart || "",
    analyticsQuarter_(base)
  ];
}

// 活動報告データ_v2 の1行から共通キー列を作る（date を省くと予定日、weekStart を省くと報告対象週）
function analyticsCommonFromRow_(row, date, weekStart) {
  const d = date !== undefined ? date : analyticsDateOnly_(row[AC.date]);
  const w = weekStart !== undefined ? weekStart : (analyticsDateOnly_(row[AC.weekStart]) || (d ? getWeekStart_(d) : ""));
  return analyticsCommon_(row[AC.email], row[AC.name], row[AC.team], row[AC.sfName], row[AC.activityId], d, w);
}

// 共通キー列の「日付」(6列目)の新しい順に並べる。並べ替えの列を変えたいときは index を渡す
function analyticsSortDesc_(rows, index) {
  const i = index === undefined ? ANALYTICS_COMMON_HEADERS.indexOf("日付") : index;
  rows.sort(function(a, b) {
    const ta = a[i] instanceof Date ? a[i].getTime() : 0;
    const tb = b[i] instanceof Date ? b[i].getTime() : 0;
    return tb - ta;
  });
  return rows;
}

// 帯同のきっかけ情報。保存された値を優先し、種別・日が空なら、きっかけの活動IDから補う
function analyticsTriggerOf_(row, latestByActivity) {
  const id = String(row[AC.triggerId] || "");
  if (!id) return { id: "", name: "", kind: "", date: "" };
  const source = latestByActivity[id];
  const kind = String(row[AC.triggerKind] || "") || (source ? triggerKindOf_(String(source[AC.type] || ""), source[AC.title]) : "");
  const date = analyticsDateOnly_(row[AC.triggerDate]) || (source ? analyticsDateOnly_(source[AC.date]) : "");
  const name = String(row[AC.triggerName] || "") || (source ? activityTitleOf_(source[AC.title]) : "");
  return { id: id, name: name, kind: kind, date: date };
}

// 創出SAL数：入力された件数（パートナー接点のSAL件数）があればそれ、無ければSAL化（調整中・調整済み）なら1
function analyticsCreatedSal_(row, salCounted) {
  const stored = toCountOrBlank_(row[AC.createdSal]);
  return stored !== "" ? stored : (salCounted ? 1 : 0);
}


function analyticsDateOnly_(value) {
  const d = toValidDate_(value);
  if (!d) return "";
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function analyticsSalStatus_(row) {
  return normalizeSalStatus_(row[AC.salStatus], row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true");
}

// 日付／日時の列は、位置（数字）ではなく見出し名で指定する（列を足してもずれないように）
function analyticsColIndexes_(headers, names) {
  return (names || []).map(function(n) {
    const i = headers.indexOf(n);
    if (i < 0) throw new Error("分析シートの見出しが見つかりません: " + n);
    return i;
  });
}

function analyticsWriteSheet_(ss, name, headers, rows, dateColNames, dateTimeColNames) {
  const dateCols = analyticsColIndexes_(headers, ["日付", "週開始日"].concat(dateColNames || []));
  const dateTimeCols = analyticsColIndexes_(headers, dateTimeColNames);
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  if (rows.length) {
    const chunk = 2000;
    for (let start = 0; start < rows.length; start += chunk) {
      const part = rows.slice(start, start + chunk);
      sheet.getRange(2 + start, 1, part.length, headers.length).setValues(part);
    }
    dateCols.forEach(function(idx) {
      sheet.getRange(2, idx + 1, rows.length, 1).setNumberFormat("yyyy-mm-dd");
    });
    dateTimeCols.forEach(function(idx) {
      sheet.getRange(2, idx + 1, rows.length, 1).setNumberFormat("yyyy-mm-dd hh:mm:ss");
    });
  }
  return sheet;
}

// ==========================================================================
// ■SECTION 3. 分析シートの作成
//   8つの分析シートを作り直します。SALの状態履歴は buildSalTimeline_、拠点サマリーは buildLocationSummary_。
// ==========================================================================

// ---------- 本体：分析シートを作り直す ----------
function rebuildAnalyticsSheets() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return "他の処理が実行中のためスキップしました。";
  try {
    const ss = getSS_();
    const source = ensureActivityDataSheet_(ss);
    const lastRow = source.getLastRow();
    // 2026-10-27：archiveOldActivityRows で移した古い行（活動報告データ_アーカイブ_年）も読む。古い順に並べるため先に置く
    const rows = readArchivedActivityRows_(ss).concat(
      lastRow >= 2 ? source.getRange(2, 1, lastRow - 1, ACTIVITY_DATA_HEADERS.length).getValues() : []);

    // 活動IDごとに最新の1行だけを残す（再保存・SAL更新で行が入れ替わっても二重計上しない）
    const latestByActivity = {};
    rows.forEach(function(row, index) {
      const type = String(row[AC.type] || "");
      if (["今週の帯同", "今週の打合せ", "今週の勉強会", "インバウンドSAL"].indexOf(type) < 0) return;
      if (isExcludedScheduleTitle_(row[AC.title])) return;
      if (isAnalyticsExcludedMember_(row[AC.email])) return;   // 2026-11-12：テストメンバーは全シートから除く（SAL状態履歴・拠点サマリーもこの一覧から作る）
      const activityId = String(row[AC.activityId] || "") || ("row-" + index);
      latestByActivity[activityId] = row;
    });

    // 2026-10-27：活動ログに遷移列を載せるため、SAL状態履歴を先に作る
        const timeline = buildSalTimeline_(ss, latestByActivity);
    // --- 1) 活動ログ（1活動＝1行）／ 提案プロダクト（1プロダクト＝1行）／ きっかけ連鎖（帯同1件＝1行） ---
    const activityHeaders = ANALYTICS_COMMON_HEADERS.concat([
      "活動区分", "活動種別", "予定名", "開始日時", "終了日時",
      "SAL進捗ステータス", "SAL化", "SAL進捗更新日時", "SAL終了理由", "SAL終了理由詳細", "創出SAL数",
      "提案プロダクト", "提案プロダクト（その他）", "勉強会テーマ", "勉強会テーマ（その他）",
      "勉強会内容", "打合せ内容",
      "きっかけ活動ID", "きっかけ種別", "きっかけ日", "きっかけ予定名", "きっかけ→帯同(日)",
       "回答ID", "回答日時", "最終更新日時",
      "初回SALステータス", "一度でも「調整中」になった", "調整中を経由し終了", "ステータス変更回数", "ステータス変遷履歴", "活動日から最終更新までの日数",
      "勉強会資料URL", "管理職の参加",   // 2026-11-10：末尾に追加（データポータルの既存の列がずれないように）
      "端末",   // 2026-11-12：保存に使った端末（スマホ／タブレット／PC）。それ以前の行は空
      "追客予定日", "待機メモ", "停滞の状態",
      "SAL終了理由（分類）"   // 2026-11-17：BANT＋Fit にそろえた終了理由（過去の理由も読み替え）   // 2026-11-13：先方都合で待つSAL。停滞の状態＝待機中／追客日／停滞／空
    ]);
    const productHeaders = ANALYTICS_COMMON_HEADERS.concat([
      "活動種別", "予定名", "プロダクト", "プロダクト（その他）", "SAL進捗ステータス", "SAL化"
    ]);
    const chainHeaders = ANALYTICS_COMMON_HEADERS.concat([
      "予定名", "提案プロダクト", "きっかけ有無", "きっかけ活動ID", "きっかけ種別", "きっかけ日", "きっかけ予定名", "きっかけ→帯同(日)",
      "①きっかけ", "③結果", "SAL進捗ステータス", "SAL化", "SAL終了理由",
      "SAL終了理由（分類）"   // 2026-11-17
    ]);
    const activityRows = [];
    const productRows = [];
    const chainRows = [];
    Object.keys(latestByActivity).forEach(function(key) {
      const row = latestByActivity[key];
      const type = String(row[AC.type] || "");
      const rawTitle = cleanScheduleName_(row[AC.title]);
      const title = activityTitleOf_(rawTitle);            // 時刻・【タグ】・顧客名・SF ID を除いた本体
      const date = analyticsDateOnly_(row[AC.date]);
      const common = analyticsCommonFromRow_(row);
      const start = toValidDate_(row[AC.startAt]);
      const end = toValidDate_(row[AC.endAt]);
      const status = analyticsSalStatus_(row);
      const salCounted = isSalCountedStatus_(status) ? 1 : 0;
      const products = String(row[AC.products] || "").trim();
      const kind = activityKindOf_(type, rawTitle);
      const trigger = analyticsTriggerOf_(row, latestByActivity);
      const triggerDays = trigger.date && date ? Math.round((date.getTime() - trigger.date.getTime()) / 86400000) : "";
      const sm = timeline.summaryByActivity[key];
      const salUpdated = analyticsDateOnly_(row[AC.salUpdatedAt]);
      const salLeadDays = (status && salUpdated && date) ? Math.round((salUpdated.getTime() - date.getTime()) / 86400000) : "";

      activityRows.push(common.concat([
  type, kind, title, start || "", end || "",
  status, status ? salCounted : "", toValidDate_(row[AC.salUpdatedAt]) || "",
  String(row[AC.lostReason] || ""), String(row[AC.lostReasonDetail] || ""), analyticsCreatedSal_(row, salCounted),
        products, String(row[AC.productsOther] || ""), String(row[AC.studyProduct] || ""), String(row[AC.studyProductOther] || ""),
        String(row[AC.studyContent] || ""), String(row[AC.meetingContent] || ""),
        trigger.id, trigger.kind, trigger.date, trigger.name, triggerDays,
        String(row[AC.responseId] || ""), toValidDate_(row[AC.answeredAt]) || "", toValidDate_(row[AC.updatedAt]) || toValidDate_(row[AC.answeredAt]) || "",
        sm ? sm.first : "", sm ? sm.viaPending : "", sm ? sm.droppedAfterPending : "", sm ? sm.changes : "", sm ? sm.path : "",
        salLeadDays,
        String(row[AC.studyUrl] || ""), String(row[AC.managerJoin] || ""),
        String(row[AC.device] || ""),
        toValidDate_(row[AC.salResumeDate]) || "", String(row[AC.salWaitMemo] || ""),
        ({ waiting: "待機中", due: "追客日", stale: "停滞" })[salStateOf_(row, status)] || "",
        lostReasonCategoryOf_(row[AC.lostReason])
      ]));

      // 帯同1件＝1行の「きっかけ連鎖」（①きっかけ → ③結果。ツリー／サンキー図／階層の表に使う。帯同そのものは共通キー列で分かる）
      if (type === "今週の帯同") {
        const triggerLabel = trigger.id
          ? trigger.kind + "｜" + (trigger.date ? (trigger.date.getMonth() + 1) + "/" + trigger.date.getDate() + " " : "") + trigger.name
          : "きっかけなし";
        chainRows.push(common.concat([
          title, products,
          trigger.id ? "あり" : "なし", trigger.id, trigger.kind, trigger.date, trigger.name, triggerDays,
          triggerLabel, status || "状態未入力",
          status, status ? salCounted : "", String(row[AC.lostReason] || ""),
          lostReasonCategoryOf_(row[AC.lostReason])
        ]));
      }

     // 提案プロダクトは複数選択なので、1プロダクト＝1行に展開する（帯同と、2026-11-12 から展示会・セミナー。勉強会テーマは分析_活動ログの「勉強会テーマ」列で見る）
      //   展示会・セミナーは顧客ごとの行に同じプロダクトが入る（顧客1人＝1行×プロダクト）
      if ((type === "今週の帯同" || type === "今週の打合せ") && products) {
        const productOther = String(row[AC.productsOther] || "").trim();
        products.split(/\s*,\s*/).filter(Boolean).forEach(function(product) {
          productRows.push(common.concat([
            kind, title, product, product === "その他" ? productOther : "", status, status ? salCounted : ""
          ]));
        });
      }
    });
    analyticsWriteSheet_(ss, ANALYTICS_SHEETS.activity, activityHeaders, analyticsSortDesc_(activityRows),
      ["きっかけ日", "追客予定日"], ["開始日時", "終了日時", "SAL進捗更新日時", "回答日時", "最終更新日時"]);
    analyticsWriteSheet_(ss, ANALYTICS_SHEETS.product, productHeaders, analyticsSortDesc_(productRows), [], []);
    analyticsWriteSheet_(ss, ANALYTICS_SHEETS.chain, chainHeaders, analyticsSortDesc_(chainRows), ["きっかけ日"], []);

   
  

     // --- 5) SAL状態履歴（状態が変わるたび1行） ---
    // 2026-10-27：分析_SAL週次スナップショットは廃止
    analyticsWriteSheet_(ss, ANALYTICS_SHEETS.salEvents, timeline.eventHeaders, timeline.eventRows, ["活動日"], []);

    // --- 6) 拠点サマリー（SF拠点×担当者×週＝1行） ---
    const location = buildLocationSummary_(latestByActivity);
    analyticsWriteSheet_(ss, ANALYTICS_SHEETS.location, location.headers, location.rows, ["最終接触日"], []);

    return "分析シートを更新しました：活動 " + activityRows.length + "件／提案プロダクト " + productRows.length + "行／きっかけ連鎖 " + chainRows.length + "行／SAL状態履歴 " + timeline.eventRows.length + "件／拠点サマリー " + location.rows.length + "行";
    } finally {            
    lock.releaseLock();            
  }
}

// ---------- SAL状態の履歴 ----------
// 元データ：「SAL更新履歴」（状態が決まった／変わるたびに1行）。
//   ・入力ページ／マイ週報での変更は、履歴にそのまま入っている。
//   ・履歴の記録を始める前の活動は「初回登録」の行が無いので、最初の状態を推定して補う（変更元＝推定初回）。
//   ・SF拠点・担当者は、活動IDで「活動報告データ_v2」の最新行から引く。
// 出力：
//   分析_SAL状態履歴            …… 活動ごとの状態変化（1変化＝1行）。日付＝状態が変わった日

function buildSalTimeline_(ss, latestByActivity) {
  const eventHeaders = ANALYTICS_COMMON_HEADERS.concat([
    "活動日", "活動種別", "予定名",
    "変更前", "変更後", "変更前SAL化", "変更後SAL化", "終了理由", "終了理由詳細", "変更元",
    "終了理由（分類）"   // 2026-11-17：BANT＋Fit にそろえた終了理由
  ]);
  // 履歴シートの行を、活動IDごとの変化イベントにまとめる
  const eventsByActivity = {};
  const historySheet = ss.getSheetByName(SAL_STATUS_HISTORY_SHEET);
  if (historySheet && historySheet.getLastRow() >= 2) {
    historySheet.getRange(2, 1, historySheet.getLastRow() - 1, SAL_STATUS_HISTORY_HEADERS.length).getValues().forEach(function(row) {
      const activityId = String(row[3] || "");
      const at = toValidDate_(row[0]);
      if (!activityId || !at) return;
      (eventsByActivity[activityId] = eventsByActivity[activityId] || []).push({
        at: at, from: String(row[7] || ""), to: String(row[8] || ""),
        reason: String(row[9] || ""), detail: String(row[10] || ""), source: String(row[11] || "マイ週報")
      });
    });
  }
  const eventRows = [];
    const summaryByActivity = {};
    Object.keys(latestByActivity).forEach(function(activityId) {
    const row = latestByActivity[activityId];
    const current = analyticsSalStatus_(row);
    const events = (eventsByActivity[activityId] || []).slice().sort(function(a, b) { return a.at - b.at; });
    if (!current && !events.length) return;           // SALに関係しない活動（勉強会など）は対象外
    if (!events.length || events[0].from !== "") {
      // 「初回登録」の記録が無い：最初の状態を推定する（履歴があれば最初の変更前、無ければ現在の状態）
      const answered = toValidDate_(row[AC.answeredAt]) || new Date();
      const firstAt = events.length ? Math.min(answered.getTime(), events[0].at.getTime() - 1000) : answered.getTime();
      events.unshift({ at: new Date(firstAt), from: "", to: events.length ? events[0].from : current, reason: "", detail: "", source: "推定初回" });
    }
    const rawTitle = cleanScheduleName_(row[AC.title]);
        // 活動ごとの遷移サマリー（分析_活動ログに載せる）
    const path = [];
    events.forEach(function(e) {
      if (e.to && path[path.length - 1] !== e.to) path.push(e.to);
    });
    const hasPending = events.some(function(e) {
      return e.to === SAL_STATUS_PENDING || e.from === SAL_STATUS_PENDING;
    });
    const finalStatus = current || events[events.length - 1].to;
    const isClosed = SAL_STATUSES_CLOSED.indexOf(finalStatus) >= 0;
    summaryByActivity[activityId] = {
      first: events[0].to,
      viaPending: hasPending ? 1 : 0,
      droppedAfterPending: (hasPending && isClosed) ? 1 : 0,
      changes: events.length - 1,
      path: path.join(" → ")
    };
       const info = {
      row: row,
      kind: activityKindOf_(String(row[AC.type] || ""), rawTitle),
      title: activityTitleOf_(rawTitle),
      date: analyticsDateOnly_(row[AC.date])
    };
    events.forEach(function(e) {
      const eventDate = analyticsDateOnly_(e.at);
      eventRows.push({ at: e.at, row: analyticsCommonFromRow_(row, eventDate, getWeekStart_(eventDate)).concat([
        info.date, info.kind, info.title,
        e.from, e.to, e.from ? (isSalCountedStatus_(e.from) ? 1 : 0) : "", isSalCountedStatus_(e.to) ? 1 : 0,
        e.reason, e.detail, e.source,
        lostReasonCategoryOf_(e.reason)
      ]) });
    });
  });
  // 発生日時の新しい順に並べてから、並べ替え用の時刻を外す（シートには出さない）
  eventRows.sort(function(a, b) { return b.at.getTime() - a.at.getTime(); });
  const sortedEventRows = eventRows.map(function(x) { return x.row; });

  return { eventHeaders: eventHeaders, eventRows: sortedEventRows, summaryByActivity: summaryByActivity };
}

// ---------- 拠点サマリー（SF拠点×担当者×週＝1行） ----------
// 拠点別に「量（帯同数・接点数）」と「質（SAL数）」を見るための集計。拠点全体の値は、データポータルで担当者をまたいで合計する。
//   接点数     ＝ 帯同・インバウンドSAL以外の活動（打合せ・個社検・勉強会・展示会・セミナー・架電・会食・移動）の件数
//   帯同SAL数  ＝ 帯同のうち、SAL化（調整済み・調整中）。帯同調整中数・帯同終了数はその内訳
//   停滞SAL数  ＝ その週の帯同のうち、今も「調整中」で停滞しているもの（server_main の salStateOf_。追客予定日までの待機中は数えない）
//   帯同以外の活動からの創出SAL数 ＝ 打合せ系で入力された「SAL件数」の合計
//   最終接触日 ＝ その担当者がその拠点で最後に活動した日（全期間。同じ拠点×担当者の行には同じ値が入るので MAX で集計する）
//   ※ SF拠点が空の活動は「拠点未設定」にまとめる（件数が活動ログと合うように）。インバウンドSALは拠点の活動ではないので含めない。
function buildLocationSummary_(latestByActivity) {
  const headers = ANALYTICS_COMMON_HEADERS.concat([
    "接点数", "勉強会数", "打合せ数", "帯同数", "帯同SAL数", "帯同調整中数", "帯同終了数", "停滞SAL数", "帯同以外の活動からの創出SAL数",
    "最終接触日", "最終接触からの日数"
  ]);
  const groups = {};
  const lastContact = {};
  Object.keys(latestByActivity).forEach(function(key) {
    const row = latestByActivity[key];
    const type = String(row[AC.type] || "");
    if (type === "インバウンドSAL") return;
    const date = analyticsDateOnly_(row[AC.date]);
    if (!date) return;
    const weekStart = analyticsDateOnly_(row[AC.weekStart]) || getWeekStart_(date);
    const email = analyticsEmail_(row[AC.email]);
    const sf = String(row[AC.sfName] || "").trim() || ANALYTICS_NO_LOCATION;
    const locKey = email + "|" + sf;
    const groupKey = locKey + "|" + weekStart.getTime();
    const g = groups[groupKey] || (groups[groupKey] = {
      email: email, name: row[AC.name], team: row[AC.team], sf: sf, weekStart: weekStart, locKey: locKey,
      contact: 0, study: 0, mtg: 0, taido: 0, taidoSal: 0, taidoPending: 0, taidoClosed: 0, stale: 0, contactSal: 0
    });
    if (!lastContact[locKey] || lastContact[locKey].getTime() < date.getTime()) lastContact[locKey] = date;
    const rawTitle = cleanScheduleName_(row[AC.title]);
    const kind = activityKindOf_(type, rawTitle);
    const status = analyticsSalStatus_(row);
    if (type === "今週の帯同") {
      g.taido++;
      if (isSalCountedStatus_(status)) g.taidoSal++;
      if (status === SAL_STATUS_PENDING) {
        g.taidoPending++;
        if (salStateOf_(row, status) === "stale") g.stale++;   // 2026-11-13：追客予定日までの待機中は停滞に数えない
      }
      if (SAL_STATUSES_CLOSED.indexOf(status) >= 0) g.taidoClosed++;
    } else {
      g.contact++;
      if (kind === "勉強会") g.study++;
      if (kind === "打合せ") g.mtg++;
      if (type === "今週の打合せ" && !status) {
        const created = toCountOrBlank_(row[AC.createdSal]);
        if (created !== "") g.contactSal += created;
      }
    }
  });
  const today = analyticsDateOnly_(new Date());
  const rows = Object.keys(groups).map(function(key) {
    const g = groups[key];
    const last = lastContact[g.locKey] || "";
    const lastDays = last ? Math.round((today.getTime() - last.getTime()) / 86400000) : "";
    return analyticsCommon_(g.email, g.name, g.team, g.sf, "", g.weekStart, g.weekStart).concat([
      g.contact, g.study, g.mtg, g.taido, g.taidoSal, g.taidoPending, g.taidoClosed, g.stale, g.contactSal,
      last, lastDays
    ]);
  });
  return { headers: headers, rows: analyticsSortDesc_(rows) };
}

// 1時間ごとに分析シートを自動更新するトリガーを作る（1回だけ実行すればOK）
function setupAnalyticsTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "rebuildAnalyticsSheets") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("rebuildAnalyticsSheets").timeBased().everyHours(1).create();
  return rebuildAnalyticsSheets();
}

// ==========================================================================
// ■SECTION 4. SAL着地見込みシートの修復
//   見出しが古いまま・対象週が文字列で重複して増える問題を直します。
// ==========================================================================

// ---------- SAL着地見込みシートの修復（1回だけ実行） ----------
// ・見出しを9列に揃える（旧6列のままで、G〜I列が見出しなし／F列が日付表示になっていた）
// ・「対象週」が文字列で比較できず保存のたびに行が増えていたため、同じ人×同じ週は最新1行に集約する
// ・列の表示形式を整える（現状SAL実績が「1900/03/06」と表示される問題の解消）
function repairSalSimSheet() {
  const ss = getSS_();
  const sheet = ss.getSheetByName(SAL_SIM_SHEET);
  if (!sheet) return "シート「" + SAL_SIM_SHEET + "」がありません。";
  const width = SAL_SIM_HEADERS.length;
  const lastRow = sheet.getLastRow();
  const values = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, width).getValues() : [];

  const latest = {};
  values.forEach(function(row) {
    const week = weeklyEntryDateKey_(row[3]);
    const key = analyticsAccountId_(row[0]) + "|" + week;
    if (!analyticsAccountId_(row[0]) || !week) return;
    const at = toValidDate_(row[8]);
    const prev = latest[key];
    if (!prev || (at && (!prev.at || at.getTime() >= prev.at.getTime()))) latest[key] = { row: row, at: at };
  });
  const cleaned = Object.keys(latest).map(function(key) {
    const r = latest[key].row.slice();
    const weekDate = toValidDate_(weeklyEntryDateKey_(r[3]) + "T00:00:00");
    r[3] = weekDate || r[3];
    // 数値なのに日付の表示形式になっていたセル（例: 66 → 1900/03/06）は、日付として読み込まれるので数値へ戻す
    [4, 5, 6, 7].forEach(function(i) { r[i] = r[i] === "" ? "" : (salSimNumber_(r[i]) || 0); });
    return r;
  }).sort(function(a, b) { return (b[3] || 0) - (a[3] || 0); });

  sheet.clearContents();
  sheet.getRange(1, 1, 1, width).setValues([SAL_SIM_HEADERS]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  if (cleaned.length) {
    sheet.getRange(2, 1, cleaned.length, width).setValues(cleaned);
    sheet.getRange(2, 4, cleaned.length, 1).setNumberFormat("yyyy-mm-dd");
    sheet.getRange(2, 5, cleaned.length, 4).setNumberFormat("0.##");
    sheet.getRange(2, 9, cleaned.length, 1).setNumberFormat("yyyy-mm-dd hh:mm:ss");
  }
  return "SAL着地見込みを修復しました：" + values.length + "行 → " + cleaned.length + "行";
}

// 日付型で読み込まれた数値セルを元の数値（シリアル値）に戻す
function salSimNumber_(value) {
  if (value instanceof Date) {
    return Math.round((Date.UTC(value.getFullYear(), value.getMonth(), value.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  return Number(value);
}
