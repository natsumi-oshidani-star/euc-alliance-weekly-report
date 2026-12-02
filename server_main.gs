// ============================================================================
// ファイル: server_main.gs（サーバー側のメイン：Googleスプレッドシートの読み書きと、画面から呼ばれる関数）
// ============================================================================
// 週報アプリ（freee 営業の活動報告）のサーバー側コードです。Google Apps Script で動きます。
// 画面（page_input / page_myreport）の JavaScript が google.script.run で呼ぶ関数と、それを支える内部関数が入っています。
// データの置き場所は 1つのスプレッドシート（SPREADSHEET_ID）。いちばん大事なシートは「活動報告データ_v2」で、
// 「1つの活動（帯同・打合せ・勉強会など）＝1行」で保存します。列の定義は SECTION 1「設定値」の ACTIVITY_DATA_COLUMNS が唯一の正解です。
//
// 【読み込まれ方】
//   ブラウザで Web アプリの URL を開く → doGet（SECTION 2「画面の入口」）→ page_input.html または page_myreport.html を返す。
//   画面の操作 → google.script.run.関数名() → このファイルの「画面から呼ぶ関数」が動く。
//
// 【目次】 …「■SECTION 番号」で検索すると、その場所に飛べます
//   1. 設定値 … ここを見れば「どのシートのどの列か」が分かる
//   2. 画面の入口 … URL を開いたときの処理
//        - doGet：URL を開いたときの入口。?page=my ならマイ週報、それ以外は入力ページを返す
//        - include：HTML テンプレートから別ファイル(css/js)を取り込む
//        - getUserFullName：ログイン中の人の氏名（旧画面用。今は getWeeklyEntryContext が返す）
//   3. ユーザー・メンバー管理 … ログイン中の人の特定とチーム情報
//        - clearMemberMasterCache：メンバー管理シートを直した直後に1回実行（キャッシュを消す）
//   4. 日付・週の計算 … 月曜始まりの週、日付の整形
//   5. 活動データのシート操作 … シートを開く・見出しを確認する・行を探す／消す
//        - archiveOldActivityRows：（管理者が手動で実行）古い行を年ごとのアーカイブシートへ移す。シートを小さく保って画面を速くする
//   6. 入力ページ：データ取得 … ページを開いたときに必要なデータを返す
//        - getWeeklyEntryContext：入力ページ起動時の1回の通信。名前・週の一覧・今週の予定をまとめて返す
//        - getInitialEventsData：指定した週のカレンダー予定（帯同/勉強会/打合せ）と保存済みの入力を返す
//        - getNextWeekScheduleData：「来週の打ち手」用に来週の予定を返す
//        - refreshSpecificDayCache：ある日のカレンダー予定を最新に同期する
//        - getPersonalStats：（旧画面用）個人の集計
//   7. 入力ページ：保存 … 1日分の保存と、日次提出状況
//        - saveDailyReportDay：入力ページの「この日を保存」。1日分を保存して日次提出状況も更新
//        - completeReport：「来週の打ち手」ページの保存
//        - saveReportProgress：（旧）週まとめ保存。今の画面では使っていない
//        - submitForm：（旧）一括送信。今の画面では使っていない
//        - getDailyCheckinWeekData：（旧画面用）週の日次提出状況
//   8. SF拠点の候補と検索 … 拠点マスタの読み込み／略称の学習／検索
//        - suggestSalesforceLocationsForSchedules：予定名のリストからSF拠点の候補をまとめて予測する
//        - searchSalesforceLocations：SF拠点を検索する（入力ページの「候補にない場合検索」）
//        - clearSfLocationCache：SF拠点マスタ・略称シートを更新した直後に1回実行（キャッシュを消す）
//        - getSfLocationBundle：（2026-11-06）入力ページを開いたときに1回だけ、拠点マスタ・自分の過去の選択・略称シートをまとめて返す（候補は画面で計算）
//   9. きっかけ活動（帯同） … 帯同のきっかけにした予定の候補と検索（任意入力）
//        - getTriggerCandidates：帯同の「きっかけ活動」候補（自分が報告した過去70日の予定）を返す
//        - searchTriggerActivities：きっかけにする予定を、予定名で検索する（前週より前の予定用）
//   10. SAL進捗・停滞アラート … SALの状態更新、7日間以上停滞の検出
//        - getSalAttention：SAL修正の件数と、7日間以上停滞しているSALを返す（入力ページの赤い帯）
//        - updateSalProgress：マイ週報でSALの状態・終了理由を更新する
//        - saveSalSimulatorConfig：SAL着地見込みの入力を保存する
//        - getPendingSalCount：（互換用）日程調整中のSAL件数
//   11. マイ週報のデータ … マイ週報ページに出すデータを作る
//        - getMyReportHistory：マイ週報ページの全データ（サマリー・履歴・SAL・アクションプラン）
//   12. 月末の振り返り … 月末の週だけ入力する振り返りと、ボタン用の今月分データ
//        - getMonthlyReviewData：月末の振り返りボタン用に、今月1か月分の活動・週ごとの打ち手と振り返りを集計して返す
//   13. アクションプラン（Docs） … Docs から自分のアクションプランを読む
//        - getMyActionPlan：アクションプラン（Googleドキュメント）を取得／更新
//        - authorizeGoogleDocsAccess：Googleドキュメントへのアクセス許可を取るため手動で1回実行
//   14. AI指示書（Gemini） … 指示書ドキュメントの読み込み
//        - getAiPromptFromDoc：Geminiに貼る指示書をGoogleドキュメントから読む
//        - generateWeeklyReviewData：週報のAI用データ（手動実行用）
//   15. 問い合わせ（Slack通知） … 「使い方・相談」フォームのSlack通知
//        - sendWeeklyAppHelpRequest：「使い方・相談」フォームの内容をSlackへ送る
//        - testWeeklyAppHelpSlackNotification：Slack通知の動作確認（手動実行用）
//   16. 管理者用（手動実行） … エディタから手動で実行する確認用
//        - checkProjectSetup：設定が合っているか・コードが最新かの診断（まずこれを実行）
//        - debugMemberHeaders：メンバー管理の見出し確認（手動実行用）
//        - debugCalendarCacheDuplicates：カレンダーキャッシュの重複確認（手動実行用）
//
// 【やりたいこと → 触る場所】
//   列（項目）を増やす／名前を変える …… SECTION 1「設定値」の ACTIVITY_DATA_COLUMNS の「末尾」に1行足す（途中に挿入しない）
//           → 保存の対応は SECTION 7「入力ページ：保存」の buildActivityRecord_、読み戻しは SECTION 6「入力ページ：データ取得」の getSavedWeeklyEntry_
//           → 分析シート（データポータル用）への反映は server_analytics.gs
//   SAL の状態名を足す／変える ………………… SECTION 1「設定値」の SAL_STATUS_*（画面側の選択肢も js_input.html で合わせる）
//   SF拠点の候補が出ない／ずれる ……………… SECTION 8「SF拠点の候補と検索」（マスタの読み込み・予測のしかた）
//   きっかけ活動の候補（除外する種類・期間） ………… SECTION 9「きっかけ活動（帯同）」の TRIGGER_*
//   7日間以上停滞の日数 ……………………………… SECTION 10「SAL進捗・停滞アラート」の SAL_STALE_DAYS
//   マイ週報の集計・Q期間 …………………………… SECTION 11「マイ週報のデータ」
//   月末の振り返り（表示する週・必須か・3層の分け方） … SECTION 12「月末の振り返り」
//   Slackへの問い合わせ通知 ………………………… SECTION 15「問い合わせ（Slack通知）」
//   ファイル名・コードが最新か分からなくなったとき … SECTION 16「管理者用（手動実行）」の checkProjectSetup を実行（結果の NG の行を共有）
//
// 【書き方のルール】
//   名前の終わりが「_」の関数は内部用（画面からは呼ばれない）。「_」なしは画面・メニュー・トリガーから呼ばれる入口。
//   列の位置を数字で書かない（row[22] ではなく row[AC.salStatus]）。AC は ACTIVITY_DATA_COLUMNS から自動で作られる。
//   スプレッドシートは getSS_() で開く（実行中は使い回すため。SpreadsheetApp.openById を直接呼ばない）。
//
// 【関連ファイル】
//   server_analytics.gs … データポータル用の分析シートを作る（このファイルの関数を使う）
//   page_input.html / js_input.html … 入力ページ。page_myreport.html / js_myreport.html … マイ週報ページ
//   00_README.gs … 全体の構成図
// ======================== ここからコード ========================

// ==========================================================================
// ■SECTION 1. 設定値
//   スプレッドシート ID、シート名、活動報告データ_v2 の列定義（ACTIVITY_DATA_COLUMNS）、SALの状態名、
//   アクションプラン用ドキュメントの ID などの「設定値」だけをまとめています。
// ==========================================================================

const SPREADSHEET_ID = "1ekHa01ymZOHDeGuAHpBSojlpRVPy9_v6P82dwh5-lLk";

const SF_LOCATION_SPREADSHEET_ID = "174nB723NHUb4gzymd6eJpfzXjGu2Jtz0XjdvxU9mTnU";

const SF_LOCATION_SHEET_BY_TEAM = {
  chigin: "地銀", otsuka: "大塚商会", shinki: "新規",
  mizuho: "みずほ", smbc: "SMBC", fbj: "FBJ"
};

// 管理者アプリ・AI連携用の統合データシート
const ACTIVITY_DATA_SHEET = "活動報告データ_v2";

const ACTIVITY_DATA_SCHEMA_VERSION = "5.8";

const ACTIVITY_DATA_COLUMNS = [
  ["version", "スキーマバージョン"],
  ["responseId", "回答ID"],
  ["answeredAt", "回答日時"],
  ["weekStart", "報告対象週開始日"],
  ["name", "回答者"],
  ["type", "活動区分"],
  ["date", "予定日"],
  ["title", "予定名"],
  ["salFlag", "SAL化"],
  ["dashin", "帯同訪問の提案"],
  ["agreement", "帯同の合意"],
  ["meetingContent", "打合せ内容"],
  ["tools", "利用ツール"],
  ["plannedMeasure", "提案予定施策"],
  ["plannedDetail", "提案内容詳細"],
  ["plannedArea", "帯同打診予定エリア"],
  ["issues", "JMへの共有・相談事項"],
  ["email", "回答者メール"],
  ["team", "所属チーム"],
  ["participants", "参加者"],
  ["studyContent", "勉強会内容"],
  ["nextAction", "来週の打ち手"],
  ["salStatus", "SAL進捗ステータス"],
  ["salUpdatedAt", "SAL進捗更新日時"],
  ["activityId", "活動ID"],
  ["salUpdatedBy", "SAL進捗更新者メール"],
  ["studyUrl", "勉強会資料URL"],
  ["studyProduct", "勉強会プロダクト"],   // 画面の呼び名は「勉強会テーマ」。列名は既存データの列に合わせるため変えない
  ["reviewTarget", "振り返り対象の打ち手"],
  ["reviewStatus", "前週の打ち手実施状況"],
  ["reviewReason", "未実施理由"],
  ["sfName", "SF拠点名"],
  ["sfId", "SF取引先ID"],
  ["startAt", "予定開始日時"],
  ["endAt", "予定終了日時"],
  ["lostReason", "SAL不成立理由"],
  ["lostReasonDetail", "SAL不成立理由詳細"],
  ["products", "提案プロダクト"],
  ["createdTaido", "創出帯同数"],
  ["createdSal", "創出SAL数"],
  ["customerName", "顧客名"],
  ["weeklyReview", "今週の振り返り"],
  ["updatedAt", "最終更新日時"],
  // --- v5.1 で末尾に追加 ---
  ["triggerId", "きっかけ活動ID"],       // 帯同のきっかけになった自分の予定（勉強会・打合せ等）の「活動ID」。任意
  ["triggerName", "きっかけ活動名"],     // その予定名（整形後。例:「BPaaS基礎研修」）。IDが消えても分かるように残す
  // --- v5.2 で末尾に追加 ---
  ["triggerKind", "きっかけ種別"],       // 【】のタグを整えた種類（打合せ／勉強会／展示会…）
  ["triggerDate", "きっかけ日"],         // そのきっかけの予定日（yyyy-MM-dd）
  // --- v5.3 で末尾に追加 ---
  ["productsOther", "提案プロダクト（その他）"],     // 帯同：プロダクトで「その他」を選んだときの自由記述（「その他」を選んだ場合は必須）
  ["studyProductOther", "勉強会プロダクト（その他）"], // 勉強会：同上
  // --- v5.4 で末尾に追加 ---
  ["monthlyReview", "月末の振り返り"],               // 「来週の打ち手」の行に保存。月末の週だけ入力（Geminiで作ったジャーナルを貼り付け）
  ["monthlyReviewMonth", "月末の振り返り対象月"],    // 上の振り返りが対象とする月（yyyy-MM。週から自動で決まる）
  // --- v5.5 で末尾に追加（2026-11-10） ---
  ["managerJoin", "管理職の参加"],                   // 【打合せ】【勉強会】で管理職が参加したか（あり／なし）。2026-11-11から必須（画面で確認）
  // --- v5.6 で末尾に追加（2026-11-11）：みずほチーム（チャネルキー mizuho）だけ入力する項目。ほかのチームは空 ---
  ["rmName", "RM"],                                  // 帯同・展示会・打合せ：先方のRM（予定名の「〇〇さん」から自動で入る。直せる）
  ["rmTenure", "RM社歴"],                            // 帯同・展示会・打合せ：1〜5／6〜10／11〜20／20〜
  ["employeeCount", "従業員数"],                     // 帯同・展示会（顧客ごと）・インバウンドSAL：1-50／51-100／101-200／201-300／301以上
  ["visitStance", "訪問スタンス"],                   // 帯同：みずほとして商談(MPB起点)／みずほとして商談(DX起点)／フリーとして同行商談
  ["salRank", "SALランク"],                          // 日程調整済みのときだけ：A／B／C
  ["salRankAReason", "ランクAの理由"],               // ランクAのときだけ（自由記述）
  ["mpbReason", "MPB導入理由"],                      // 帯同で提案プロダクトに「MPB（みずほ）」があるとき（自由記述・任意）
  ["businessModel", "ビジネスモデル"],               // 顧客の会社のビジネスモデル：BtoB／BtoC（帯同・展示会の顧客ごと・インバウンドSAL）
  ["mpbFreeeSal", "MPB×freee連携SAL"],               // 帯同でMPBを提案し、SAL（調整中・調整済み）のとき：口座振替／カード（複数可）
  ["remarks", "備考欄"],                             // 帯同：自由記述（任意）
  // --- v5.7 で末尾に追加（2026-11-12）：保存に使った端末（ブラウザ側で判定した目安。正確でなくてよい傾向用）---
  ["device", "端末"],                                // スマホ／タブレット／PC（UAの文字列そのものは保存しない）
  // --- v5.8 で末尾に追加（2026-11-13）：先方都合で日程調整を待つSAL（状態は「日程調整中」のまま）---
  ["salResumeDate", "追客予定日"],                   // この日まで「待機中」（停滞アラートを出さない）。予定日から3日過ぎたら停滞
  ["salWaitMemo", "待機メモ"]                        // 追客予定日を入れたときの一言（必須。例：12月の決算後に検討したい）
];

const ACTIVITY_DATA_HEADERS = ACTIVITY_DATA_COLUMNS.map(function(c) { return c[1]; });

// 列名→0始まりの列位置。row[AC.salStatus] のように参照し、列番号の直書きをしない。
const AC = ACTIVITY_DATA_COLUMNS.reduce(function(map, c, i) { map[c[0]] = i; return map; }, {});

const SAL_STATUS_CONFIRMED = "AE商談の日程調整済み";

const SAL_STATUS_PENDING = "AE商談の日程調整中";

const SAL_STATUS_CLOSED = "帯同訪問にて終了";

const SAL_STATUS_EXHIBITION_CLOSED = "展示会・セミナーにて終了";

const SAL_STATUS_CALL_CLOSED = "架電にて終了";  // ★架電用に追加

const SAL_STATUS_NO_ANSWER = "不出";  // ★架電用に追加

// 2026-11-17：インバウンドSALがキャンセルになったとき（マイデータの「SAL進捗を修正」で選ぶ）。SAL数から外れる。理由は自由記述（終了理由「その他」＋詳細）
const SAL_STATUS_INBOUND_CANCELED = "インバウンドSALキャンセル";

const SAL_STATUSES = [SAL_STATUS_CONFIRMED, SAL_STATUS_PENDING, SAL_STATUS_CLOSED, SAL_STATUS_EXHIBITION_CLOSED, SAL_STATUS_CALL_CLOSED, SAL_STATUS_NO_ANSWER, SAL_STATUS_INBOUND_CANCELED];

// 「終了」系（終了理由が必要なステータス）
const SAL_STATUSES_CLOSED = [SAL_STATUS_CLOSED, SAL_STATUS_EXHIBITION_CLOSED, SAL_STATUS_CALL_CLOSED, SAL_STATUS_INBOUND_CANCELED];

const SAL_STATUS_HISTORY_SHEET = "SAL更新履歴";

// SAL更新履歴：SALの状態が「決まった／変わった」たびに1行。変更元＝初回登録／入力ページ／マイ週報（時系列の分析に使う）
const SAL_STATUS_HISTORY_HEADERS = ["更新日時", "更新者メール", "更新者", "活動ID", "回答ID", "予定日", "予定名", "変更前", "変更後", "終了理由", "終了理由詳細", "変更元"];

// 同じDoc内に、日付スマートチップと人物スマートチップで追記・更新する運用。
const ACTION_PLAN_DOC_ID = "1_rRHJkewvtcLz8eyLYg7F3MpysyLXiEawXzvqvc-oUs";

// teamKey → 読み込み対象ドキュメントID
const ACTION_PLAN_DOC_BY_TEAM = {
  chigin: ACTION_PLAN_DOC_ID,
  shinki: "1HDpuul4d-w2fMvDcpMsvWbaBu-Q8fPqtw2dzJnyz8aQ",   // 新規・コニカ
  otsuka: "1U2uYoMRoMui-DNgs9y2lPZWZbeYGgNmcevZ4moxWqRo",   // 大塚
  fbj:    "1U2uYoMRoMui-DNgs9y2lPZWZbeYGgNmcevZ4moxWqRo",   // FBJ（大塚と同一ドキュメント）
  mizuho: "1pmTeZ_S8KoWIK0WXkmpG_ZgCL9BcIfuV2lGrowj7ZFg",   // みずほ（week2MTG_メガバン）
  smbc:   "1pmTeZ_S8KoWIK0WXkmpG_ZgCL9BcIfuV2lGrowj7ZFg"    // SMBC（みずほと同一ドキュメント）
};

const ACTION_PLAN_TAB_NAME_BY_EMAIL = {
  "haruka-tokuda@freee.co.jp": "Haruka Tokuda",
  "taichi-ikeda@freee.co.jp": "Taichi Ikeda",
  "masaya-iwata@freee.co.jp": "Masaya Iwata",
  "shunta-kageyama@freee.co.jp": "Shunta Kageyama",
  "kokichi-saito@freee.co.jp": "Kokichi Saito",
  "shun-matsumura@freee.co.jp": "Shun Matsumura",
  "tetsuya-sasaki@freee.co.jp": "Tetsuya Sasaki",
  "takumi-niwa@freee.co.jp": "Takumi Niwa",
  "yuma-tatamidani@freee.co.jp": "Yuma Tatamidani",
  "masahiro-morino@freee.co.jp": "Masahiro Morino",
  "kento-oshima@freee.co.jp": "Kento Oshima",
  "dai-ito@freee.co.jp": "Daiki Ito",
  "ryosuke-kihara@freee.co.jp": "Ryosuke Kihara",
  "takehiro-sugimoto@freee.co.jp": "Takehiro Sugimoto",
  "yukiko-gawase@freee.co.jp": "Yukiko Gawase",
  "yusuke-murata@freee.co.jp": "Yusuke Murata",
  "riko-kuriyama@freee.co.jp": "Riko Kuriyama",
  "natsumi-oshidani@freee.co.jp": "Natsumi Oshidani",
  "masahiro-takei@freee.co.jp": "Masahiro Takei"
};

// ページごとの抽出キーワード定義
const KEYWORDS_TAIDO = ["【帯同", "【同行"];

const KEYWORDS_STUDY = ["【勉強会"];

const KEYWORDS_MTG = [
  "【打合せ", "【打ち合わせ", "【打ちあわせ", "【打合",
  "【展示会", "【セミナー", "【移動", "【会食", "【個社検",
  "【Sync", "【sync", "【SYNC", "【IS架電", "【架電",
  "【AE同席", "【AE商談"
];

const GEMINI_NEXT_WEEK_CALENDAR_TAGS = [
  "【帯同", "【同行",
  "【勉強会", "【展示会", "【セミナー",
  "【移動", "【会食", "【個社検",
  "【打合せ", "【打ち合わせ", "【打ちあわせ", "【打合"
];

const WEEKLY_ENTRY_LOOKBACK_WEEKS = 3;

const DAILY_CHECKIN_SHEET = "日次提出状況";

const DAILY_CHECKIN_HEADERS = [
  "対象日", "報告対象週開始日", "回答者メール", "回答者", "所属チーム",
  "提出状態", "更新日時", "回答ID"
];

const DAILY_STATUS_SUBMITTED = "提出済み";

const DAILY_STATUS_NO_ACTIVITY = "活動なし";

const DAILY_STATUS_OFF = "休暇・非稼働";

const DAILY_STATUSES = [DAILY_STATUS_SUBMITTED, DAILY_STATUS_NO_ACTIVITY, DAILY_STATUS_OFF];

const MEMBER_MASTER_SHEET_NAME = "メンバー管理";

const MEMBER_MASTER_CACHE_KEY = "memberMaster:v2";

const MEMBER_MASTER_REQUIRED_HEADERS = [
  "チャネルキー", "チャネル名", "氏名", "メールアドレス", "Slack ID",
  "在籍状況", "集計対象", "通知対象", "利用開始日", "利用終了日", "管理者通知"
];

const EXTRA_LOCATION_CHANNEL_HEADER = "拠点マスタ追加チャネル";

const EXCLUDED_SCHEDULE_TAG_PATTERN_ = /【\s*(AE同席|AE商談|Sync)/i;
function isExcludedScheduleTitle_(title) {
  return EXCLUDED_SCHEDULE_TAG_PATTERN_.test(String(title || ""));
}
const OPTIONAL_CUSTOMER_TAG_PATTERN_ = /【\s*セミナー/;
function isOptionalCustomerTitle_(title) {
  return OPTIONAL_CUSTOMER_TAG_PATTERN_.test(String(title || ""));
}

// ==========================================================================
// ■SECTION 2. 画面の入口
//   Web アプリの URL を開いたときの入口（doGet）。?page=my でマイ週報、それ以外は入力ページを返します。
// ==========================================================================

/**
 * 画面を2つに分けている（読み込む処理を必要な分だけにして軽くするため）。
 *   ?page=input … 入力する／来週の打ち手（既定）  → index.html
 *   ?page=my    … マイ週報                       → myreport.html
 * 他の画面へは、入力ページの「?week=YYYY-MM-DD&date=YYYY-MM-DD」「?view=ai」で
 * 修正対象の週・日や「来週の打ち手」を直接開ける。
 */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const page = String(params.page || "input").toLowerCase();
  const isMyReport = page === "my" || page === "myreport";
  const dateOnly = function(value) { return /^\d{4}-\d{2}-\d{2}$/.test(String(value || "")) ? String(value) : ""; };
  const initial = {
    week: dateOnly(params.week),
    date: dateOnly(params.date),
    view: String(params.view || "") === "ai" ? "ai" : "",
    section: ["summary", "history", "sal"].indexOf(String(params.section || "")) >= 0 ? String(params.section) : "",
    // 2026-10-27：マイ週報で「前回表示した数字」を先に出すとき、同じ人のデータかを確かめるために使う
    viewer: String(Session.getActiveUser().getEmail() || "").trim().toLowerCase().split("@")[0]
  };
  const template = HtmlService.createTemplateFromFile(isMyReport ? "page_myreport" : "page_input");
  template.portalUrl = ScriptApp.getService().getUrl();
  // </script> などでHTMLが壊れないよう、< を無害な形にしてから埋め込む
  template.initialParams = JSON.stringify(initial).replace(/</g, "\\u003c");
  return template.evaluate()
    .setTitle(isMyReport ? "マイデータ｜活動ログアプリ" : "活動ログアプリ")   // 2026-11-17：「週報アプリ」→「活動ログアプリ」
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function getUserFullName() {
  return getCurrentUserContext_().name;
}

// ==========================================================================
// ■SECTION 3. ユーザー・メンバー管理
//   Session のメールアドレスから「誰か・どのチームか」を決めます（メンバー管理シートが元）。
//   管理者に通知する Slack ID などもここで読みます。
// ==========================================================================

function getTeamsConfig_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(MEMBER_MASTER_CACHE_KEY);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (error) {
      cache.remove(MEMBER_MASTER_CACHE_KEY);
    }
  }

  try {
    const ss = getSS_();
    const sheet = ss.getSheetByName(MEMBER_MASTER_SHEET_NAME);
    if (!sheet) {
      throw new Error("「" + MEMBER_MASTER_SHEET_NAME + "」シートが見つかりません。");
    }

    const values = sheet.getDataRange().getValues();
    if (values.length < 2) {
      throw new Error("「" + MEMBER_MASTER_SHEET_NAME + "」にメンバーが登録されていません。");
    }

    const headers = values[0].map(function(value) { return String(value || "").trim(); });
    const headerIndex = {};
    headers.forEach(function(header, index) {
      if (header) headerIndex[header] = index;
    });
    const missingHeaders = MEMBER_MASTER_REQUIRED_HEADERS.filter(function(header) {
      return headerIndex[header] == null;
    });
    if (missingHeaders.length) {
      throw new Error("メンバー管理の必須列が不足しています：" + missingHeaders.join("、"));
    }

    const teams = {};
    values.slice(1).forEach(function(row) {
      const teamKey = String(row[headerIndex["チャネルキー"]] || "").trim().toLowerCase();
      const channelName = String(row[headerIndex["チャネル名"]] || "").trim();
      const name = String(row[headerIndex["氏名"]] || "").trim();
      const email = String(row[headerIndex["メールアドレス"]] || "").trim().toLowerCase();
      if (!teamKey || !name || !email) return;

      if (!teams[teamKey]) teams[teamKey] = [];
      teams[teamKey].push({
        name: name,
        email: email,
        slack_id: String(row[headerIndex["Slack ID"]] || "").trim(),
        status: String(row[headerIndex["在籍状況"]] || "").trim(),
        aggregate: memberMasterFlag_(row[headerIndex["集計対象"]], false),
        notify: memberMasterFlag_(row[headerIndex["通知対象"]], false),
        start_date_key: memberMasterDateKey_(row[headerIndex["利用開始日"]]),
        end_date_key: memberMasterDateKey_(row[headerIndex["利用終了日"]]),
        admin_notify: memberMasterFlag_(row[headerIndex["管理者通知"]], false),
        channelName: channelName,
        extraLocationChannels: String(row[headerIndex[EXTRA_LOCATION_CHANNEL_HEADER]] || "")
          .split(/[,、]/)
          .map(function(s) { return s.trim().toLowerCase(); })
          .filter(Boolean)
      });
    });

    if (!Object.keys(teams).length) {
      throw new Error("有効なメンバー行を読み込めませんでした。");
    }
    cache.put(MEMBER_MASTER_CACHE_KEY, JSON.stringify(teams), 600);   // 2026-11-06：60秒→10分（直した直後は clearMemberMasterCache を実行）
    return teams;
  } catch (error) {
    console.error("メンバー管理の読込に失敗しました：" + error.message);
    throw new Error("メンバー管理を読み込めませんでした。シートの列名と入力内容を確認してください。");
  }
}

function memberMasterFlag_(value, fallbackValue) {
  if (typeof value === "boolean") return value;
  const text = String(value == null ? "" : value).trim().toLowerCase();
  if (!text) return Boolean(fallbackValue);
  return ["true", "1", "yes", "on", "対象", "有効", "稼働中", "○", "◯", "はい"].indexOf(text) >= 0;
}

function memberMasterDateKey_(value) {
  if (!value) return "";
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, timezone, "yyyy-MM-dd");
  }
  const text = String(value || "").trim();
  const parsed = new Date(text);
  return isNaN(parsed.getTime()) ? "" : Utilities.formatDate(parsed, timezone, "yyyy-MM-dd");
}

function isMemberEffective_(member, now) {
  if (!member) return false;


  const todayKey = Utilities.formatDate(now || new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  if (member.start_date_key && todayKey < member.start_date_key) return false;
  if (member.end_date_key && todayKey > member.end_date_key) return false;
  return true;
}

function getAdminSlackMentionIds_() {
  const ids = [];
  const seen = {};
  const teams = getTeamsConfig_();
  Object.keys(teams).forEach(function(teamKey) {
    teams[teamKey].forEach(function(member) {
      const slackId = String(member.slack_id || "").trim();
      if (!member.admin_notify || !isMemberEffective_(member, new Date())) return;
      if (!/^U[A-Z0-9]+$/i.test(slackId) || seen[slackId]) return;
      seen[slackId] = true;
      ids.push(slackId);
    });
  });
  return ids;
}

function clearMemberMasterCache() {
  CacheService.getScriptCache().remove(MEMBER_MASTER_CACHE_KEY);
  return "メンバー管理キャッシュを更新しました。";
}

function getCurrentUserContext_() {
  const userEmail = String(Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  const accountId = userEmail.split("@")[0];
  if (!accountId) {
    throw new Error("Googleアカウントを確認できませんでした。社内アカウントで開き直してください。");
  }

  const teams = getTeamsConfig_();
  let matched = null;
  Object.keys(teams).some(function(teamKey) {
    return teams[teamKey].some(function(member) {
      if (String(member.email || "").toLowerCase().split("@")[0] !== accountId) return false;
      matched = { teamKey: teamKey, member: member };
      return true;
    });
  });

  if (!matched) {
    throw new Error("メンバー管理に登録されていません。管理者へお問い合わせください。");
  }

  const member = matched.member;
  const isTestUser = String(member.status || "").trim() === "テスト要員";
  if (!isMemberEffective_(member, new Date()) || (!member.aggregate && !isTestUser)) {
    throw new Error("現在は活動ログアプリの利用対象外です。管理者へお問い合わせください。");
  }

  return {
    email: userEmail,
    accountId: accountId,
    name: member.name,
    teamKey: matched.teamKey,
    channelName: member.channelName || matched.teamKey,
    slackId: member.slack_id || "",
    status: member.status || "",
    aggregate: Boolean(member.aggregate),
    notify: Boolean(member.notify),
    extraLocationChannels: member.extraLocationChannels || []
  };
}

function getMemberNameCounts_() {
  const counts = {};
  for (const teamKey in getTeamsConfig_()) {
    getTeamsConfig_()[teamKey].forEach(member => {
      counts[member.name] = (counts[member.name] || 0) + 1;
    });
  }
  return counts;
}

// ==========================================================================
// ■SECTION 4. 日付・週の計算
//   報告対象週（月曜始まり）の計算や、日付文字列の整形。ほかの全セクションから使われます。
// ==========================================================================

function parseWeekStartKey_(value) {
  const text = String(value || "").trim();
  const match = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;
  const date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 0, 0, 0, 0);
  if (isNaN(date.getTime())) return null;
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd") === text ? date : null;
}

function getEarliestWeeklyEntryDate_(now) {
  const currentWeek = getWeekStart_(now || new Date());
  const lookbackStart = new Date(currentWeek.getTime());
  lookbackStart.setDate(lookbackStart.getDate() - ((WEEKLY_ENTRY_LOOKBACK_WEEKS - 1) * 7));
  return lookbackStart;
}

function resolveReportWeekStart_(weekStartKey, now) {
  const currentWeek = getWeekStart_(now || new Date());
  const parsed = weekStartKey ? parseWeekStartKey_(weekStartKey) : currentWeek;
  if (!parsed || parsed.getDay() !== 1) {
    throw new Error("報告対象週を確認できませんでした。週を選び直してください。");
  }
  const targetWeek = getWeekStart_(parsed);
  const earliest = getEarliestWeeklyEntryDate_(currentWeek);
  if (targetWeek.getTime() > currentWeek.getTime()) {
    throw new Error("未来の週は入力できません。");
  }
  if (targetWeek.getTime() < earliest.getTime()) {
    throw new Error("入力可能な期間を過ぎています。管理者へご相談ください。");
  }
  return targetWeek;
}

function formatWeeklyEntryLabel_(monday) {
  const timezone = Session.getScriptTimeZone();
  const friday = new Date(monday.getTime());
  friday.setDate(friday.getDate() + 4);
  return Utilities.formatDate(monday, timezone, "M/d") + "（月）〜" +
    Utilities.formatDate(friday, timezone, "M/d") + "（金）";
}

function weeklyEntryDateKey_(value) {
  const raw = String(value == null ? "" : value).trim();
  const directMatch = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (directMatch) return directMatch[1] + "-" + directMatch[2] + "-" + directMatch[3];
  const parsed = toValidDate_(value);
  return parsed ? Utilities.formatDate(parsed, Session.getScriptTimeZone(), "yyyy-MM-dd") : "";
}

function formatActivityDateTime_(dateKey, value) {
  const match = String(value || "").trim().match(/^(\d{1,2}):(\d{2})/);
  if (!match) return "";
  return String(dateKey || "") + "T" + String(Number(match[1])).padStart(2, "0") + ":" + match[2] + ":00+09:00";
}

function formatCachedEventTime_(value) {
  const text = String(value || "").trim();
  const match = text.match(/^(\d{1,2}):(\d{2})/);
  if (match) {
    const hour = Number(match[1]);
    const minute = Number(match[2]);
    if (hour >= 0 && hour <= 23 && minute >= 0 && minute <= 59) {
      return "[" + String(hour).padStart(2, "0") + ":" + String(minute).padStart(2, "0") + "]";
    }
  }
  const date = toValidDate_(value);
  return date ? "[" + Utilities.formatDate(date, Session.getScriptTimeZone(), "HH:mm") + "]" : "";
}

function getWeekStart_(date) {
  const d = new Date(date);
  const day = d.getDay();
  d.setDate(d.getDate() - (day === 0 ? 6 : day - 1));
  d.setHours(0, 0, 0, 0);
  return d;
}

function toValidDate_(value) {
  if (!value) return null;
  const date = value instanceof Date ? new Date(value.getTime()) : new Date(value);
  return isNaN(date.getTime()) ? null : date;
}

function formatHistoryDate_(value, pattern) {
  const date = toValidDate_(value);
  return date ? Utilities.formatDate(date, Session.getScriptTimeZone(), pattern) : String(value || "");
}

// ==========================================================================
// ■SECTION 5. 活動データのシート操作
//   「活動報告データ_v2」シートを安全に扱うための共通部品です。見出しの確認（列が増えたら自動で追記）、
//   行の検索、回答IDごとの削除などをします。他のセクションはここを経由してシートを触ります。
// ==========================================================================

// 1回の実行中は同じスプレッドシートを使い回す（openById は呼ぶたびに数百ミリ秒かかる）
let __spreadsheet = null;

function getSS_() {
  if (!__spreadsheet) __spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  return __spreadsheet;
}

// 見出しから列を引く（見出し名で検証するため、列追加でズレない）
function acCol_(key) { return AC[key] + 1; }

// SAL化として数えるステータス（調整済み・調整中）
function isSalCountedStatus_(status) { return status === SAL_STATUS_CONFIRMED || status === SAL_STATUS_PENDING; }

function deleteResponseRowsForDate_(sheet, responseId, activityDate) {
  const targetDate = String(activityDate || "").trim();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  // 判定に必要な左側の列（回答ID・活動区分・予定日）だけを読む
  const rows = sheet.getRange(2, 1, lastRow - 1, AC.date + 1).getValues();
  const deletableTypes = ["今週の帯同", "今週の勉強会", "今週の打合せ", "報告のみ", "インバウンドSAL"];
  const targets = [];
  for (let index = 0; index < rows.length; index++) {
    const values = rows[index];
    if (String(values[AC.responseId] || "").trim() !== responseId) continue;
    if (weeklyEntryDateKey_(values[AC.date]) !== targetDate) continue;
    if (deletableTypes.indexOf(String(values[AC.type] || "").trim()) >= 0) targets.push(index + 2);
  }
  deleteSheetRowsDescending_(sheet, targets);
}

// 直近（修正できる期間）の回答行だけを読む。複数の関数で使い回して、シートの読み取りを1回にする。
function loadRecentActivityRows_() {
  const sheet = ensureActivityDataSheet_(getSS_());
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { rows: [], firstRow: 2 };
  const earliest = getEarliestWeeklyEntryDate_(new Date());
  // 2026-11-06：開始行は、シートの末尾から探す（回答日時の列を全行読まない）
  const firstRow = findFirstRecentActivityRow_(sheet, earliest);
  if (firstRow > lastRow) return { rows: [], firstRow: firstRow };
  return {
    rows: sheet.getRange(firstRow, 1, lastRow - firstRow + 1, ACTIVITY_DATA_HEADERS.length).getValues(),
    firstRow: firstRow
  };
}

/**
 * 既存の画面データを、管理者アプリとAIが読み取りやすい1枚の表へ変換して保存する。
 * 1予定＝1行。予定がない回答も「報告のみ」として1行残す。
 */
function normalizeSalStatus_(status, legacySalFlag) {
  const value = String(status || "").trim();
  if (SAL_STATUSES.indexOf(value) >= 0) return value;
  return legacySalFlag ? SAL_STATUS_CONFIRMED : "";
}

// プロダクトの「その他」：選択肢の名前と、自由記述が必須かどうかの判定（画面側の入力チェックと同じルールを、サーバーでも守る）
const PRODUCT_OTHER_LABEL = "その他";

function productsIncludeOther_(products) {
  const list = Array.isArray(products) ? products : String(products || "").split(/\s*,\s*/);
  return list.indexOf(PRODUCT_OTHER_LABEL) >= 0;
}

// 「その他」を選んでいるときだけ自由記述を保存する（選んでいないのに文字が残っていても保存しない）
function productOtherText_(products, otherText) {
  return productsIncludeOther_(products) ? String(otherText || "").trim() : "";
}

// 保存の前に呼ぶ。「その他」を選んでいて自由記述が空なら止める（行を消す前に判定すること。消したあとだと、その日の入力が失われる）
function assertProductOtherFilled_(details) {
  assertSalResumeFilled_(details);   // 2026-11-13：追客予定日（行を消す前に確認）
  (details || []).forEach(function(item) {
    if (item.type === "今週の帯同" && productsIncludeOther_(item.proposedProducts) && !String(item.proposedProductsOther || "").trim()) {
      throw new Error("帯同の「提案プロダクト」で「その他」を選んだ場合は、内容を入力してください。");
    }
    if (item.type === "今週の打合せ" && /【\s*(展示会|セミナー)/.test(String(item.scheduleName || "")) && productsIncludeOther_(item.proposedProducts) && !String(item.proposedProductsOther || "").trim()) {
      throw new Error("展示会・セミナーの「提案プロダクト」で「その他」を選んだ場合は、内容を入力してください。");
    }
    if (item.type === "今週の勉強会" && productsIncludeOther_(item.studyProduct) && !String(item.studyProductOther || "").trim()) {
      throw new Error("勉強会の「勉強会テーマ」で「その他」を選んだ場合は、内容を入力してください。");
    }
  });
}

// 2026-11-12：保存に使った端末。画面（js_input の detectDeviceType）が判定した値のうち、決まった3つだけ保存する
const DEVICE_TYPES = ["スマホ", "タブレット", "PC"];
function deviceTypeOf_(value) {
  const v = String(value || "").trim();
  return DEVICE_TYPES.indexOf(v) >= 0 ? v : "";
}

// 件数の入力（SAL件数など）を、0以上の整数にそろえる。数でない・マイナスは空欄（保存しない）
function toCountOrBlank_(value) {
  if (value === null || value === undefined || String(value).trim() === "") return "";
  const n = Number(value);
  if (!isFinite(n) || n < 0) return "";
  return Math.min(Math.floor(n), 9999);
}

function toNumberOrBlank_(value) {
  if (value === null || value === undefined || value === "") return "";
  const n = Number(value);
  return isNaN(n) ? "" : n;
}

function assertOwnedResponse_(sheet, responseId, userContext) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error("保存済みの回答を確認できませんでした。");
  const match = sheet.getRange(2, acCol_("responseId"), lastRow - 1, 1)
    .createTextFinder(responseId)
    .matchEntireCell(true)
    .findNext();
  const storedAccountId = match
    ? String(sheet.getRange(match.getRow(), acCol_("email")).getValue() || "").trim().toLowerCase().split("@")[0]
    : "";
  const owned = storedAccountId && storedAccountId === userContext.accountId;
  if (!owned) throw new Error("保存済みの回答を確認できませんでした。前のページから保存し直してください。");
}

// 連続する行はまとめて削除する（1行ずつ deleteRow するより速い）
function deleteSheetRowsDescending_(sheet, rowNumbers) {
  if (!rowNumbers.length) return;
  const sorted = rowNumbers.slice().sort(function(a, b) { return b - a; });
  let start = sorted[0], count = 1;
  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i] === start - 1) { start = sorted[i]; count++; }
    else { sheet.deleteRows(start, count); start = sorted[i]; count = 1; }
  }
  sheet.deleteRows(start, count);
}

function deleteResponseRows_(sheet, responseId, targetTypes) {
  const typeSet = targetTypes ? targetTypes.reduce(function(result, type) {
    result[type] = true;
    return result;
  }, {}) : null;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const rows = sheet.getRange(2, 1, lastRow - 1, AC.type + 1).getValues();
  const targets = [];
  for (let index = 0; index < rows.length; index++) {
    if (String(rows[index][AC.responseId] || "") !== responseId) continue;
    if (typeSet && !typeSet[String(rows[index][AC.type] || "")]) continue;
    targets.push(index + 2);
  }
  deleteSheetRowsDescending_(sheet, targets);
}

let __activityHeaderOkSheetId = null;

function ensureActivityDataSheet_(ss) {
  let sheet = ss.getSheetByName(ACTIVITY_DATA_SHEET);
  if (!sheet) sheet = ss.insertSheet(ACTIVITY_DATA_SHEET);
  // 同じ実行の中で見出しを検証済みなら、検証（複数回のシート読み取り）を省く
  if (__activityHeaderOkSheetId !== null && __activityHeaderOkSheetId === sheet.getSheetId()) return sheet;
  const width = ACTIVITY_DATA_HEADERS.length;
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, width).setValues([ACTIVITY_DATA_HEADERS]);
    sheet.setFrozenRows(1);
    __activityHeaderOkSheetId = sheet.getSheetId();
    return sheet;
  }
  if (sheet.getMaxColumns() < width) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  }
  const currentHeaders = sheet.getRange(1, 1, 1, width).getValues()[0];
  if (currentHeaders[AC.salResumeDate] === "再開予定日") {   // 2026-11-13：列名を「追客予定日」に変えた（先に作られていた見出しを直す）
    sheet.getRange(1, acCol_("salResumeDate")).setValue(ACTIVITY_DATA_HEADERS[AC.salResumeDate]);
    currentHeaders[AC.salResumeDate] = ACTIVITY_DATA_HEADERS[AC.salResumeDate];
  }
  if (currentHeaders[AC.issues] === "その他・特記事項") {
    sheet.getRange(1, acCol_("issues")).setValue(ACTIVITY_DATA_HEADERS[AC.issues]);
    currentHeaders[AC.issues] = ACTIVITY_DATA_HEADERS[AC.issues];
  }
  // 見出しが空の列（新しく追加した列）だけ見出しを補完する。既存の見出しは書き換えない。
  for (let i = 0; i < width; i++) {
    if (!currentHeaders[i]) {
      sheet.getRange(1, i + 1).setValue(ACTIVITY_DATA_HEADERS[i]);
      currentHeaders[i] = ACTIVITY_DATA_HEADERS[i];
    }
  }
  const mismatches = [];
  ACTIVITY_DATA_HEADERS.forEach(function(header, index) {
    if (currentHeaders[index] !== header) mismatches.push((index + 1) + "列目：想定「" + header + "」／実際「" + currentHeaders[index] + "」");
  });
  if (mismatches.length) throw new Error(ACTIVITY_DATA_SHEET + " の見出しが想定と異なります。" + mismatches.join("、"));
  __activityHeaderOkSheetId = sheet.getSheetId();
  return sheet;
}

function ensureSalStatusHistorySheet_(ss) {
  let sheet = ss.getSheetByName(SAL_STATUS_HISTORY_SHEET);
  if (!sheet) sheet = ss.insertSheet(SAL_STATUS_HISTORY_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, SAL_STATUS_HISTORY_HEADERS.length).setValues([SAL_STATUS_HISTORY_HEADERS]);
    sheet.setFrozenRows(1);
    return sheet;
  }
  // 既存の履歴シート（9列）へ「終了理由」「終了理由詳細」の見出しを追加する
  if (sheet.getMaxColumns() < SAL_STATUS_HISTORY_HEADERS.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), SAL_STATUS_HISTORY_HEADERS.length - sheet.getMaxColumns());
  }
  const current = sheet.getRange(1, 1, 1, SAL_STATUS_HISTORY_HEADERS.length).getValues()[0];
  for (let i = 0; i < SAL_STATUS_HISTORY_HEADERS.length; i++) {
    if (!current[i]) sheet.getRange(1, i + 1).setValue(SAL_STATUS_HISTORY_HEADERS[i]);
  }
  return sheet;
}

// 予定名から、集計の邪魔になる部分を取り除く: 先頭の [10:00]、最初の【タグ】、「｜顧客名」、末尾に付いたSalesforce ID
// 例: "[16:00] 【打ち合わせ】FBJ愛知_営業一部  006fP00000lrEszQAE" → "FBJ愛知_営業一部"
function activityTitleOf_(title) {
  return String(title || "")
    .replace(/^\s*\[[^\]]*\]\s*/, "")
    .replace(/^【[^】]*】\s*/, "")
    .split("｜")[0]
    .replace(/\s+0[0-9A-Za-z]{14}(?:[0-9A-Za-z]{3})?\s*$/, "")
    .replace(/\s+/g, " ")
    .trim();
}

function hasInvalidScheduleTime_(value) {
  return /^\s*\[(?:NaN:NaN|Invalid Date)\]/i.test(String(value || ""));
}

function cleanScheduleName_(value) {
  return String(value || "")
    .replace(/^\s*\[(?:NaN:NaN|Invalid Date)\]\s*/i, "")
    .trim();
}

function normalizeScheduleDedupKey_(value) {
  if (!value) return "";
  return String(value)
    // [10:00], [9:00], [10:00-11:00], [NaN:NaN], [Invalid Date] などの先頭表記を除去
    .replace(/^\[(?:NaN:NaN|Invalid Date|\d{1,2}:\d{2}(?:[~-]\d{1,2}:\d{2})?)\]\s*/i, "")
    .replace(/[　\s]+/g, " ")
    .trim()
    .toLowerCase();
}

function findFirstActivityRowBySubmittedAt_(sheet, threshold) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  // 回答日時の列を1回で読み、メモリ上で二分探索する（1行ずつ読むと数十回のシート呼び出しになり遅い）
  const values = sheet.getRange(2, acCol_("answeredAt"), lastRow - 1, 1).getValues();
  let low = 0;
  let high = values.length - 1;
  let answer = values.length;
  while (low <= high) {
    const middle = Math.floor((low + high) / 2);
    const submittedAt = toValidDate_(values[middle][0]);
    if (!submittedAt || submittedAt.getTime() >= threshold.getTime()) {
      answer = middle;
      high = middle - 1;
    } else {
      low = middle + 1;
    }
  }
  return answer + 2;
}
// 2026-11-06：直近（数週間分）の行の開始位置を、シートの「末尾から」探す。
// findFirstActivityRowBySubmittedAt_ は回答日時の列を全行読むので、行が増えるほど遅くなる。
// 直近の行だけが要るとき（入力ページの読み込み・保存）は、末尾から読めば、たいてい1回の小さな読み取りで済む。
// 遡る期間が長いとき（半年・1年）は、今までどおり findFirstActivityRowBySubmittedAt_ を使う。
const RECENT_ROW_SCAN_CHUNK = 3000;

function findFirstRecentActivityRow_(sheet, threshold) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  const column = acCol_("answeredAt");
  const limit = threshold.getTime();
  let end = lastRow;
  let chunk = RECENT_ROW_SCAN_CHUNK;
  while (end >= 2) {
    const start = Math.max(2, end - chunk + 1);
    const values = sheet.getRange(start, column, end - start + 1, 1).getValues();
    const first = toValidDate_(values[0][0]);
    if (start === 2 || (first && first.getTime() < limit)) {
      // この範囲の中に境目がある：findFirstActivityRowBySubmittedAt_ と同じ二分探索
      let low = 0;
      let high = values.length - 1;
      let answer = values.length;
      while (low <= high) {
        const middle = Math.floor((low + high) / 2);
        const submittedAt = toValidDate_(values[middle][0]);
        if (!submittedAt || submittedAt.getTime() >= limit) {
          answer = middle;
          high = middle - 1;
        } else {
          low = middle + 1;
        }
      }
      return start + answer;
    }
    end = start - 1;
    chunk *= 2;   // 足りなければ、読む量を倍にしてさらに遡る（読み取りの回数を少なくする）
  }
  return 2;
}


// --------------------------------------------------------------------------
// 古い行のアーカイブ（2026-10-27 追加。管理者が手動で実行する。自動では動かない）
//   「活動報告データ_v2」が大きくなるほど、画面の読み込み・保存（行の削除）が遅くなるため、
//   回答日時が ACTIVITY_ARCHIVE_KEEP_MONTHS か月より前の行を、年ごとのシート「活動報告データ_アーカイブ_年」へ移す。
//   分析シート（server_analytics.gs）はアーカイブも読むので、分析の数字は変わらない。
//   ※実行する前に：管理者ダッシュボード（別のGASプロジェクト）が古い行を読んでいないか確認すること。
//     読んでいる場合は、ダッシュボード側も readArchivedActivityRows_ と同じようにアーカイブを読むよう直してから実行する。
// --------------------------------------------------------------------------
const ACTIVITY_ARCHIVE_SHEET_PREFIX = "活動報告データ_アーカイブ_";
const ACTIVITY_ARCHIVE_KEEP_MONTHS = 13;   // マイ週報（今の四半期＋前月）・SAL案件（直近1年）より長く残す

/**
 * 【管理者が手動で実行】古い行をアーカイブシートへ移す。何行移したかを返す。
 */
function archiveOldActivityRows() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSS_();
    const sheet = ensureActivityDataSheet_(ss);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return "移す行はありません。";
    const cutoff = new Date();
    cutoff.setMonth(cutoff.getMonth() - ACTIVITY_ARCHIVE_KEEP_MONTHS);
    const firstKeepRow = Math.min(findFirstActivityRowBySubmittedAt_(sheet, cutoff), lastRow + 1);
    const moveCount = firstKeepRow - 2;
    if (moveCount <= 0) return "移す行はありません（" + Utilities.formatDate(cutoff, Session.getScriptTimeZone(), "yyyy/MM/dd") + "より前の行はありません）。";
    const width = ACTIVITY_DATA_HEADERS.length;
    const rows = sheet.getRange(2, 1, moveCount, width).getValues();
    const rowsByYear = {};
    rows.forEach(function(row) {
      const answeredAt = toValidDate_(row[AC.answeredAt]);
      const year = answeredAt ? String(answeredAt.getFullYear()) : "日付なし";
      (rowsByYear[year] = rowsByYear[year] || []).push(row);
    });
    // 先にアーカイブへ書き、書けたことを確かめてから元の行を消す（途中で失敗してもデータを失わない）
    Object.keys(rowsByYear).forEach(function(year) {
      const archive = ensureActivityArchiveSheet_(ss, year);
      archive.getRange(archive.getLastRow() + 1, 1, rowsByYear[year].length, width).setValues(rowsByYear[year]);
    });
    SpreadsheetApp.flush();
    sheet.deleteRows(2, moveCount);
    const message = moveCount + "行をアーカイブへ移しました（" + Object.keys(rowsByYear).map(function(year) { return year + "：" + rowsByYear[year].length + "行"; }).join("／") + "）。";
    console.log(message);
    return message;
  } finally {
    lock.releaseLock();
  }
}

function ensureActivityArchiveSheet_(ss, year) {
  const name = ACTIVITY_ARCHIVE_SHEET_PREFIX + year;
  const width = ACTIVITY_DATA_HEADERS.length;
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.setFrozenRows(1);
  }
  if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  sheet.getRange(1, 1, 1, width).setValues([ACTIVITY_DATA_HEADERS]).setFontWeight("bold");
  return sheet;
}

// アーカイブシートの行を、古い年から順に返す（列は ACTIVITY_DATA_HEADERS と同じ並び）
function readArchivedActivityRows_(ss) {
  const width = ACTIVITY_DATA_HEADERS.length;
  return ss.getSheets()
    .filter(function(sheet) { return sheet.getName().indexOf(ACTIVITY_ARCHIVE_SHEET_PREFIX) === 0; })
    .sort(function(a, b) { return a.getName().localeCompare(b.getName()); })
    .reduce(function(all, sheet) {
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) return all;
      const readWidth = Math.min(width, sheet.getLastColumn());
      return all.concat(sheet.getRange(2, 1, lastRow - 1, readWidth).getValues().map(function(row) {
        while (row.length < width) row.push("");
        return row;
      }));
    }, []);
}

// ==========================================================================
// ■SECTION 6. 入力ページ：データ取得
//   入力ページを開いたとき（getWeeklyEntryContext）や、週を切り替えたとき（getInitialEventsData）に、
//   カレンダー予定と「すでに保存した入力」を返します。予定はキャッシュ_チーム名 シートから読みます。
// ==========================================================================

function getWeeklyEntryContext() {
  const now = new Date();
  const currentWeek = getWeekStart_(now);
  const earliest = getEarliestWeeklyEntryDate_(now);
  const timezone = Session.getScriptTimeZone();
  const userContext = getCurrentUserContext_();
  const responseStates = {};


  // 直近の行を1回だけ読み、後続の「今週の予定」の取得にも使い回す
  const recent = loadRecentActivityRows_();
  const rows = recent.rows;
  if (rows.length) {
    rows.forEach(row => {
      const storedAccountId = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
      if (!storedAccountId || storedAccountId !== userContext.accountId) return;
      const responseId = String(row[AC.responseId] || "").trim();
      const weekStart = toValidDate_(row[AC.weekStart]);
      if (!responseId || !weekStart) return;
      const weekKey = Utilities.formatDate(getWeekStart_(weekStart), timezone, "yyyy-MM-dd");
      const submittedAt = toValidDate_(row[AC.answeredAt]);
      const submittedAtMs = submittedAt ? submittedAt.getTime() : 0;
      const stateKey = weekKey + "|" + responseId;
      if (!responseStates[stateKey]) {
        responseStates[stateKey] = {
          weekKey: weekKey,
          responseId: responseId,
          submittedAtMs: submittedAtMs,
          completed: false
        };
      } else {
        responseStates[stateKey].submittedAtMs = Math.max(responseStates[stateKey].submittedAtMs, submittedAtMs);
      }
      if (String(row[AC.type] || "") === "来週の打ち手") responseStates[stateKey].completed = true;
    });
  }
  const latestByWeek = {};
  Object.keys(responseStates).forEach(key => {
    const state = responseStates[key];
    if (!latestByWeek[state.weekKey] || latestByWeek[state.weekKey].submittedAtMs < state.submittedAtMs) {
      latestByWeek[state.weekKey] = state;
    }
  });
  const options = [];
  const currentWeekKey = Utilities.formatDate(currentWeek, timezone, "yyyy-MM-dd");
  const previousWeek = new Date(currentWeek.getTime());
  previousWeek.setDate(previousWeek.getDate() - 7);
  const previousWeekKey = Utilities.formatDate(previousWeek, timezone, "yyyy-MM-dd");
  for (let date = new Date(currentWeek.getTime()); date.getTime() >= earliest.getTime(); date.setDate(date.getDate() - 7)) {
    const weekDate = new Date(date.getTime());
    const weekKey = Utilities.formatDate(weekDate, timezone, "yyyy-MM-dd");
    const saved = latestByWeek[weekKey] || null;
    options.push({
      weekKey: weekKey,
      label: formatWeeklyEntryLabel_(weekDate),
      isCurrent: weekKey === currentWeekKey,
      isPrevious: weekKey === previousWeekKey,
      completed: Boolean(saved && saved.completed),
      hasSavedReport: Boolean(saved),
      responseId: saved ? saved.responseId : ""
    });
  }
  const defaultOption = options.find(option => option.isCurrent) || options[0] || null;
  const result = {
    options: options,
    defaultWeekKey: defaultOption ? defaultOption.weekKey : "",
    allSubmitted: false,
    userName: userContext.name,
    teamKey: userContext.teamKey   // 2026-11-11：みずほチームだけ追加の入力欄を出すため
  };
  // 名前・週の一覧・今週の予定を1回の通信でまとめて返す（画面を開いた直後の待ち時間を短くするため）。
  // 失敗しても週の選択は使えるので、画面側で個別に取得し直せるようにしておく。
  try {
    if (result.defaultWeekKey) result.initialEvents = getInitialEventsData(result.defaultWeekKey, recent);
  } catch (error) {
    result.initialEvents = null;
  }
  return result;
}

function getSavedWeeklyEntry_(weekStart, userContext, preloaded) {
  const timezone = Session.getScriptTimeZone();
  const targetWeekKey = Utilities.formatDate(getWeekStart_(weekStart), timezone, "yyyy-MM-dd");
  const rows = (preloaded || loadRecentActivityRows_()).rows;
  if (!rows.length) return null;
  const responses = {};
  rows.forEach(row => {
    const storedAccountId = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
    if (!storedAccountId || storedAccountId !== userContext.accountId) return;
    const storedWeekStart = toValidDate_(row[AC.weekStart]);
    const responseId = String(row[AC.responseId] || "").trim();
    if (!storedWeekStart || !responseId) return;
    const storedWeekKey = Utilities.formatDate(getWeekStart_(storedWeekStart), timezone, "yyyy-MM-dd");
    if (storedWeekKey !== targetWeekKey) return;
    const submittedAt = toValidDate_(row[AC.answeredAt]);
    const submittedAtMs = submittedAt ? submittedAt.getTime() : 0;
    if (!responses[responseId]) {
      responses[responseId] = {
        responseId: responseId,
        submittedAtMs: submittedAtMs,
        completed: false,
        issues: "",
        reviewTargetAction: "",
        actionReviewStatus: "",
        actionReviewReason: "",
        nextAction: "",
        weeklyReview: "",
        monthlyReview: "",
        savedAtByDate: {},
        items: []
      };
    }
    const report = responses[responseId];
    report.submittedAtMs = Math.max(report.submittedAtMs, submittedAtMs);
    const rowDateKey = weeklyEntryDateKey_(row[AC.date]);
    report.savedAtByDate[rowDateKey] = Math.max(report.savedAtByDate[rowDateKey] || 0, submittedAtMs);
    if (String(row[AC.issues] || "").trim()) report.issues = String(row[AC.issues] || "").trim();
    const type = String(row[AC.type] || "").trim();
    if (type === "来週の打ち手") {
      report.completed = true;
      report.reviewTargetAction = String(row[AC.reviewTarget] || "").trim();
      report.actionReviewStatus = String(row[AC.reviewStatus] || "").trim();
      report.actionReviewReason = String(row[AC.reviewReason] || "").trim();
      report.nextAction = String(row[AC.nextAction] || row[AC.plannedDetail] || "").trim();
      report.weeklyReview = String(row[AC.weeklyReview] || "").trim();
      report.monthlyReview = String(row[AC.monthlyReview] || "").trim();
      return;
    }
    if (type !== "今週の帯同" && type !== "今週の勉強会" && type !== "今週の打合せ" && type !== "インバウンドSAL") return;
    report.items.push({
      type: type,
      dateTimeStr: weeklyEntryDateKey_(row[AC.date]),
      scheduleName: cleanScheduleName_(row[AC.title]),
      // 打合せ（展示会・セミナー・架電）のSAL進捗も復元する
      salStatus: normalizeSalStatus_(row[AC.salStatus], (type === "今週の帯同" || type === "インバウンドSAL") ? row[AC.salFlag] : false),
      customerName: String(row[AC.customerName] || ""),
      proposalStatus: type === "今週の勉強会" ? String(row[AC.dashin] || "").trim() : "",
      agreementStatus: (type === "今週の勉強会" || type === "今週の打合せ") ? String(row[AC.agreement] || "").trim() : "",
      meetingContent: type === "今週の打合せ" ? String(row[AC.meetingContent] || "").trim() : "",
      tools: type === "今週の打合せ" ? String(row[AC.tools] || "").trim() : "",
      participants: type === "今週の勉強会" ? String(row[AC.participants] || "").trim() : "",
      studyContent: type === "今週の勉強会" ? String(row[AC.studyContent] || "").trim() : "",
      studyMaterialUrl: type === "今週の勉強会" ? String(row[AC.studyUrl] || "").trim() : "",
      studyProduct: type === "今週の勉強会" ? String(row[AC.studyProduct] || "").trim() : "",
      studyProductOther: type === "今週の勉強会" ? String(row[AC.studyProductOther] || "").trim() : "",
      activityId: String(row[AC.activityId] || ""),
      sfLocationName: String(row[AC.sfName] || ""),
      sfAccountId: String(row[AC.sfId] || ""),
      startAt: String(row[AC.startAt] || ""),
      endAt: String(row[AC.endAt] || ""),
      salLostReason: String(row[AC.lostReason] || ""),
      salLostReasonDetail: String(row[AC.lostReasonDetail] || ""),
      proposedProducts: String(row[AC.products] || ""),
      proposedProductsOther: String(row[AC.productsOther] || ""),
      createdTaido: String(row[AC.createdTaido] || ""),
      createdSal: String(row[AC.createdSal] || ""),
      triggerActivityId: String(row[AC.triggerId] || ""),
      triggerActivityName: String(row[AC.triggerName] || ""),
      triggerActivityKind: String(row[AC.triggerKind] || ""),
      triggerActivityDate: weeklyEntryDateKey_(row[AC.triggerDate]),
      managerJoin: (type === "今週の勉強会" || type === "今週の打合せ") ? String(row[AC.managerJoin] || "").trim() : "",
      // 2026-11-11：みずほチームの項目
      rmName: String(row[AC.rmName] || ""),
      rmTenure: String(row[AC.rmTenure] || ""),
      employeeCount: String(row[AC.employeeCount] || ""),
      visitStance: String(row[AC.visitStance] || ""),
      salResumeDate: salResumeDateKey_(row),        // 2026-11-13：追客予定日・待機メモ
      salWaitMemo: String(row[AC.salWaitMemo] || ""),
      salRank: String(row[AC.salRank] || ""),
      salRankAReason: String(row[AC.salRankAReason] || ""),
      mpbReason: String(row[AC.mpbReason] || ""),
      businessModel: String(row[AC.businessModel] || ""),
      mpbFreeeSal: String(row[AC.mpbFreeeSal] || ""),
      remarks: String(row[AC.remarks] || "")
    });
  });
  const sorted = Object.keys(responses)
    .map(responseId => responses[responseId])
    .sort((a, b) => b.submittedAtMs - a.submittedAtMs);
  const latest = sorted[0] || null;
  if (!latest) return null;
  // 2026-10-27：同じ週が複数の回答IDに分かれていたら、日付ごとに「後から保存した回答」の入力を合わせて復元する（マイ週報の集計と同じ考え方）
  if (sorted.length > 1) {
    const ownerByDate = latestOwnerByDate_(sorted);
    const mergedItems = [];
    sorted.forEach(response => {
      response.items.forEach(item => {
        if (ownerByDate[item.dateTimeStr] === response.responseId) mergedItems.push(item);
      });
    });
    latest.items = mergedItems;
    if (!latest.issues) latest.issues = (sorted.find(response => response.issues) || {}).issues || "";
  }
  delete latest.submittedAtMs;
  delete latest.savedAtByDate;
  return latest;
}

function mergeSavedWeeklyEvents_(result, savedReport) {
  if (!savedReport || !savedReport.items) return;
  savedReport.items.forEach(item => {
    const map = item.type === "今週の帯同" ? result.taido
      : item.type === "今週の勉強会" ? result.study
      : item.type === "今週の打合せ" ? result.meeting
      : null;
    if (!map || map[item.dateTimeStr] === undefined || !item.scheduleName) return;
    const targetKey = normalizeScheduleDedupKey_(item.scheduleName);
    const exists = map[item.dateTimeStr].some(event => normalizeScheduleDedupKey_(
      event && typeof event === "object" ? event.title : event
    ) === targetKey);
    if (!exists) map[item.dateTimeStr].push({
      title:item.scheduleName,
      startAt:item.startAt || "",
      endAt:item.endAt || "",
      calendarEventId:""
    });
  });
}

function getInitialEventsData(weekStartKey, preloaded) {
  const monday = resolveReportWeekStart_(weekStartKey, new Date());
  const timezone = Session.getScriptTimeZone();
  const userContext = getCurrentUserContext_();
  const recent = preloaded || loadRecentActivityRows_();
  const savedReport = getSavedWeeklyEntry_(monday, userContext, recent);
  const previousMonday = new Date(monday.getTime());
  previousMonday.setDate(previousMonday.getDate() - 7);
  const previousWeekReport = getSavedWeeklyEntry_(previousMonday, userContext, recent);
  // 2026-11-06：前週の「来週の打ち手」（V列）を先に使う（前週を直したあとでも最新が届くように）。なければ、この週に保存した「振り返り対象の打ち手」
  const previousWeekAction = previousWeekReport && previousWeekReport.nextAction
    ? previousWeekReport.nextAction
    : savedReport && savedReport.reviewTargetAction
      ? savedReport.reviewTargetAction
      : "";
  const result = {
    weekKey: Utilities.formatDate(monday, timezone, "yyyy-MM-dd"),
    weekLabel: formatWeeklyEntryLabel_(monday),
    taido: {},
    study: {},
    meeting: {},
    savedReport: savedReport,
    previousWeekAction: previousWeekAction,
    dailyWeek: buildDailyCheckinWeekData_(Utilities.formatDate(monday, timezone, "yyyy-MM-dd"), userContext, getSS_()),
    skipTaidoSfLocation: userContext.channelName === "コニカ"   // コニカは帯同のSF拠点紐づけ不要（勉強会・打合せは必須のまま）
  };
  for (let dayOffset = 0; dayOffset < 5; dayOffset++) {
    const day = new Date(monday.getTime());
    day.setDate(day.getDate() + dayOffset);
    const dayKey = Utilities.formatDate(day, timezone, "yyyy-MM-dd");
    result.taido[dayKey] = [];
    result.study[dayKey] = [];
    result.meeting[dayKey] = [];
  }
  const accountId = userContext.accountId;
  let teamKey = userContext.teamKey || "";
  if (!teamKey) {
    for (const team in getTeamsConfig_()) {
      for (const member of getTeamsConfig_()[team]) {
        if (member.email.split("@")[0].toLowerCase() === accountId) {
          teamKey = team;
          break;
        }
      }
      if (teamKey) break;
    }
  }
  if (teamKey) {
    const cacheSheet = getSS_().getSheetByName("キャッシュ_" + teamKey);
    if (cacheSheet && cacheSheet.getLastRow() >= 2) {
      const rows = cacheSheet.getDataRange().getValues();
      for (let rowIndex = 1; rowIndex < rows.length; rowIndex++) {
        if (String(rows[rowIndex][1]).toLowerCase().split("@")[0] !== accountId) continue;
        const rowDate = toValidDate_(rows[rowIndex][0]);
        if (!rowDate) continue;
        const rowDateStr = Utilities.formatDate(rowDate, timezone, "yyyy-MM-dd");
        if (result.taido[rowDateStr] === undefined) continue;
        let eventsList = [];
        try {
          eventsList = JSON.parse(rows[rowIndex][2] || "[]");
        } catch (error) {
          eventsList = [];
        }
        eventsList.forEach(event => {
          const title = String(event.title || "");
          const timeStr = formatCachedEventTime_(event.start);
          const formattedTitle = [timeStr, title].filter(Boolean).join(" ");
          const eventData = {
            title: formattedTitle,
            startAt: formatActivityDateTime_(rowDateStr, event.start),
            endAt: formatActivityDateTime_(rowDateStr, event.end),
            calendarEventId: String(event.id || "")
          };
          if (KEYWORDS_TAIDO.some(keyword => title.includes(keyword))) result.taido[rowDateStr].push(eventData);
          if (KEYWORDS_STUDY.some(keyword => title.includes(keyword))) result.study[rowDateStr].push(eventData);
          if (KEYWORDS_MTG.some(keyword => title.includes(keyword))) result.meeting[rowDateStr].push(eventData);
        });
      }
    }
  }
  mergeSavedWeeklyEvents_(result, savedReport);
  return result;
}

function getNextWeekScheduleData(reportWeekStartKey) {
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  const monday = resolveReportWeekStart_(reportWeekStartKey, new Date());
  monday.setDate(monday.getDate() + 7);
  monday.setHours(0, 0, 0, 0);
  const endExclusive = new Date(monday.getTime());
  endExclusive.setDate(endExclusive.getDate() + 7);
  const sunday = new Date(endExclusive.getTime());
  sunday.setDate(sunday.getDate() - 1);
  const dayLabels = ["日", "月", "火", "水", "木", "金", "土"];
  const schedules = CalendarApp.getDefaultCalendar()
    .getEvents(monday, endExclusive)
    .map(event => {
      const title = String(event.getTitle() || "").trim();
      const tag = GEMINI_NEXT_WEEK_CALENDAR_TAGS.find(value => title.includes(value));
      if (!tag) return null;
      const start = event.getStartTime();
      return {
        startMs: start.getTime(),
        dateText: Utilities.formatDate(start, timezone, "M/d") + "(" + dayLabels[start.getDay()] + ")",
        timeText: event.isAllDayEvent() ? "終日" : Utilities.formatDate(start, timezone, "HH:mm"),
        tag: tag,
        scheduleName: title
      };
    })
    .filter(Boolean)
    .sort((a, b) => a.startMs - b.startMs)
    .map(item => {
      delete item.startMs;
      return item;
    });
  const currentMonday = getWeekStart_(new Date());
  const scheduleWeekKey = Utilities.formatDate(monday, timezone, "yyyy-MM-dd");
  const currentWeekKey = Utilities.formatDate(currentMonday, timezone, "yyyy-MM-dd");
  const relativeLabel = scheduleWeekKey === currentWeekKey ? "今週"
    : monday.getTime() > currentMonday.getTime() ? "来週"
    : "報告週の翌週";
  return {
    sourceReportWeekKey: Utilities.formatDate(new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() - 7), timezone, "yyyy-MM-dd"),
    scheduleWeekKey: scheduleWeekKey,
    relativeLabel: relativeLabel,
    weekLabel: Utilities.formatDate(monday, timezone, "M/d") + "〜" + Utilities.formatDate(sunday, timezone, "M/d") + "（" + relativeLabel + "）",
    schedules: schedules
  };
}

function refreshSpecificDayCache(dateStr) {
  const targetDay = new Date(dateStr);
  const startTime = new Date(targetDay.getTime()); startTime.setHours(0, 0, 0, 0);
  const endTime = new Date(targetDay.getTime()); endTime.setHours(23, 59, 59, 999);
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  const events = CalendarApp.getDefaultCalendar().getEvents(startTime, endTime);
  const result = { taido: [], study: [], meeting: [] };

  events.forEach(event => {
    const title = String(event.getTitle() || "").trim();
    const start = event.getStartTime();
    const end = event.getEndTime();
    const timeStr = event.isAllDayEvent()
      ? "[終日]"
      : "[" + Utilities.formatDate(start, timezone, "HH:mm") + "]";
    const eventData = {
      title: [timeStr, title].filter(Boolean).join(" "),
      startAt: Utilities.formatDate(start, timezone, "yyyy-MM-dd'T'HH:mm:ssXXX"),
      endAt: Utilities.formatDate(end, timezone, "yyyy-MM-dd'T'HH:mm:ssXXX"),
      calendarEventId: String(event.getId() || "")
    };

    // 【変更箇所】キーワードに合致するものをそれぞれの箱に仕分ける
    if (KEYWORDS_TAIDO.some(keyword => title.includes(keyword))) {
      result.taido.push(eventData);
    } else if (KEYWORDS_STUDY.some(keyword => title.includes(keyword))) {
      result.study.push(eventData);
    } else if (KEYWORDS_MTG.some(keyword => title.includes(keyword))) {
      result.meeting.push(eventData);
    }
  });

  return result;
}

function getPersonalStats() {
  try {
    const userEmail = Session.getActiveUser().getEmail();
    const accountId = userEmail.split('@')[0].toLowerCase();
    let teamKey = ""; let targetQ = 80;
    for (const team in getTeamsConfig_()) {
      for (const member of getTeamsConfig_()[team]) { if (member.email.split('@')[0].toLowerCase() === accountId) { teamKey = team; if (team === 'chigin' || team === 'shinki') targetQ = 60; break; } }
    }
    if (!teamKey) return { taidoQ: 0, studyQ: 0, targetQ: targetQ };

    const ss = getSS_();
    const sheet = ss.getSheetByName("キャッシュ_" + teamKey);
    if (!sheet) return { taidoQ: 0, studyQ: 0, targetQ: targetQ };

    const rows = sheet.getDataRange().getValues();
    let tQ = 0, studyQ = 0;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]).toLowerCase().split('@')[0] !== accountId) continue;
      const rowD = new Date(rows[i][0]); if (rowD > new Date()) continue;
      const evs = JSON.parse(rows[i][2] || "[]");
      evs.forEach(ev => {
        const title = ev.title || "";
        if (KEYWORDS_TAIDO.some(k => title.includes(k))) { tQ++; }
        if (KEYWORDS_STUDY.some(k => title.includes(k))) { studyQ++; }
      });
    }
    return { taidoQ: tQ, studyQ: studyQ, targetQ: targetQ };
  } catch (e) { return null; }
}

// ==========================================================================
// ■SECTION 7. 入力ページ：保存
//   「この日を保存」の本体です。画面の入力1件を buildActivityRecord_ で「1行」に変換して追記します。
//   列を足したときは buildActivityRecord_ に対応を書きます（列順は ACTIVITY_DATA_COLUMNS が決める）。
//   日次提出状況（その日が提出済みか）もここで更新します。
// ==========================================================================

function ensureDailyCheckinSheet_(ss) {
  let sheet = ss.getSheetByName(DAILY_CHECKIN_SHEET);
  if (!sheet) sheet = ss.insertSheet(DAILY_CHECKIN_SHEET);
  if (sheet.getMaxColumns() < DAILY_CHECKIN_HEADERS.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), DAILY_CHECKIN_HEADERS.length - sheet.getMaxColumns());
  }
  const current = sheet.getRange(1, 1, 1, DAILY_CHECKIN_HEADERS.length).getDisplayValues()[0];
  if (current.join("|") !== DAILY_CHECKIN_HEADERS.join("|")) {
    sheet.getRange(1, 1, 1, DAILY_CHECKIN_HEADERS.length).setValues([DAILY_CHECKIN_HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// 2026-11-06：preloadedRows（日次提出状況の行）を渡すと、シートを読み直さない（保存の直後に使う）
// ---- 日本の祝日（画面の js_common と、管理者アプリのコード.gs にも同じものがある）（2026-11-06。祝日法のルールで計算する。外のカレンダーは読まない） ----
// 決まった日付の祝日・ハッピーマンデー・春分/秋分の日（計算式。2099年まで）・振替休日・国民の休日。
// 祝日の法律が変わったとき（新しい祝日など）は、ここを直す。返す値は { 'yyyy-MM-dd': '祝日名' }
var JP_HOLIDAY_CACHE_ = {};
function jpHolidaysOfYear_(year) {
  if (JP_HOLIDAY_CACHE_[year]) return JP_HOLIDAY_CACHE_[year];
  var map = {};
  var key = function(m, d) { return year + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); };
  var nthMonday = function(m, n) {
    var first = new Date(year, m - 1, 1).getDay();
    return 1 + ((8 - first) % 7) + (n - 1) * 7;
  };
  var add = function(m, d, name) { map[key(m, d)] = name; };
  add(1, 1, '元日');
  add(1, nthMonday(1, 2), '成人の日');
  add(2, 11, '建国記念の日');
  add(2, 23, '天皇誕生日');
  add(3, Math.floor(20.8431 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4)), '春分の日');
  add(4, 29, '昭和の日');
  add(5, 3, '憲法記念日');
  add(5, 4, 'みどりの日');
  add(5, 5, 'こどもの日');
  add(7, nthMonday(7, 3), '海の日');
  add(8, 11, '山の日');
  add(9, nthMonday(9, 3), '敬老の日');
  add(9, Math.floor(23.2488 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4)), '秋分の日');
  add(10, nthMonday(10, 2), 'スポーツの日');
  add(11, 3, '文化の日');
  add(11, 23, '勤労感謝の日');
  var toKey = function(date) { return date.getFullYear() + '-' + ('0' + (date.getMonth() + 1)).slice(-2) + '-' + ('0' + date.getDate()).slice(-2); };
  // 国民の休日：前後の日が祝日に挟まれた平日（9月の敬老の日と秋分の日の間など）
  Object.keys(map).forEach(function(k) {
    var p = k.split('-').map(Number);
    var next = new Date(p[0], p[1] - 1, p[2] + 2);
    var middle = new Date(p[0], p[1] - 1, p[2] + 1);
    if (map[toKey(next)] && !map[toKey(middle)] && middle.getDay() !== 0) map[toKey(middle)] = '国民の休日';
  });
  // 振替休日：祝日が日曜なら、その後の最初の祝日でない日
  Object.keys(map).sort().forEach(function(k) {
    var p = k.split('-').map(Number);
    var date = new Date(p[0], p[1] - 1, p[2]);
    if (date.getDay() !== 0) return;
    var sub = new Date(p[0], p[1] - 1, p[2] + 1);
    while (map[toKey(sub)]) sub.setDate(sub.getDate() + 1);
    if (sub.getFullYear() === year) map[toKey(sub)] = '振替休日';
  });
  JP_HOLIDAY_CACHE_[year] = map;
  return map;
}
// dateKey（yyyy-MM-dd）が祝日なら祝日名、そうでなければ空
function jpHolidayName_(dateKey) {
  var year = Number(String(dateKey || '').slice(0, 4));
  if (!year) return '';
  return jpHolidaysOfYear_(year)[String(dateKey).slice(0, 10)] || '';
}

function buildDailyCheckinWeekData_(weekStartKey, userContext, ss, preloadedRows) {
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  const monday = resolveReportWeekStart_(weekStartKey, new Date());
  const weekKey = Utilities.formatDate(monday, timezone, "yyyy-MM-dd");
  const todayKey = Utilities.formatDate(new Date(), timezone, "yyyy-MM-dd");
  const rows = preloadedRows || readDailyCheckinRows_(ensureDailyCheckinSheet_(ss || getSS_()));
  const savedByDate = {};
  rows.forEach(row => {
    const email = String(row[2] || "").trim().toLowerCase();
    const date = toValidDate_(row[0]);
    if (email !== String(userContext.email || "").trim().toLowerCase() || !date) return;
    const dateKey = Utilities.formatDate(date, timezone, "yyyy-MM-dd");
    const updatedAt = toValidDate_(row[6]);
    const updatedAtMs = updatedAt ? updatedAt.getTime() : 0;
    if (!savedByDate[dateKey] || savedByDate[dateKey].updatedAtMs <= updatedAtMs) {
      savedByDate[dateKey] = {
        status: String(row[5] || "").trim(),
        responseId: String(row[7] || "").trim(),
        updatedAtMs: updatedAtMs
      };
    }
  });
  const labels = ["月", "火", "水", "木", "金"];
  const days = labels.map((weekday, offset) => {
    const date = new Date(monday.getTime());
    date.setDate(date.getDate() + offset);
    const dateKey = Utilities.formatDate(date, timezone, "yyyy-MM-dd");
    const saved = savedByDate[dateKey] || {};
    return {
      dateKey: dateKey,
      weekday: weekday,
      dateText: Utilities.formatDate(date, timezone, "M/d") + "（" + weekday + "）",
      status: DAILY_STATUSES.indexOf(saved.status) >= 0 ? saved.status : "",
      responseId: saved.responseId || "",
      isToday: dateKey === todayKey,
      isFuture: dateKey > todayKey,
      holiday: jpHolidayName_(dateKey)   // 2026-11-10：祝日は入力しなくても「済」扱い（営業日に数えない）
    };
  });
  return {
    weekKey: weekKey,
    weekLabel: formatWeeklyEntryLabel_(monday),
    days: days,
    complete: days.every(day => Boolean(day.status) || Boolean(day.holiday))
  };
}

function getDailyCheckinCalendar_(userContext, ss) {
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  const sheet = ensureDailyCheckinSheet_(ss || getSS_());
  if (sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_CHECKIN_HEADERS.length).getValues();
  const email = String(userContext.email || "").trim().toLowerCase();
  const latestByDate = {};
  rows.forEach((row, index) => {
    const date = toValidDate_(row[0]);
    if (!date || String(row[2] || "").trim().toLowerCase() !== email) return;
    const dateKey = Utilities.formatDate(date, timezone, "yyyy-MM-dd");
    const updatedAt = toValidDate_(row[6]);
    const updatedAtMs = updatedAt ? updatedAt.getTime() : 0;
    const current = latestByDate[dateKey];
    if (!current || current.updatedAtMs < updatedAtMs || (current.updatedAtMs === updatedAtMs && current.index < index)) {
      latestByDate[dateKey] = {
        dateKey: dateKey,
        status: DAILY_STATUSES.indexOf(String(row[5] || "").trim()) >= 0 ? String(row[5] || "").trim() : "",
        responseId: String(row[7] || "").trim(),
        updatedAtText: updatedAt ? Utilities.formatDate(updatedAt, timezone, "M月d日 HH:mm") : "",
        updatedAtMs: updatedAtMs,
        index: index
      };
    }
  });
  return Object.keys(latestByDate).sort().map(key => ({
    dateKey: latestByDate[key].dateKey,
    status: latestByDate[key].status,
    responseId: latestByDate[key].responseId,
    updatedAtText: latestByDate[key].updatedAtText
  }));
}

function getDailyCheckinWeekData(weekStartKey) {
  return buildDailyCheckinWeekData_(
    weekStartKey,
    getCurrentUserContext_(),
    getSS_()
  );
}

// 2026-11-06：preloadedRows（日次提出状況の行）を渡すと、シートを読み直さない。書いたあとの行（メモリ上）を返す
function upsertDailyCheckin_(sheet, payload, userContext, responseId, now, preloadedRows) {
  const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
  const date = toValidDate_(payload.activityDate);
  if (!date) throw new Error("対象日を確認できませんでした。");
  const dateKey = Utilities.formatDate(date, timezone, "yyyy-MM-dd");
  const email = String(userContext.email || "").trim().toLowerCase();
  const rows = preloadedRows || readDailyCheckinRows_(sheet);
  let targetIndex = -1;
  rows.forEach((row, index) => {
    const rowDate = toValidDate_(row[0]);
    const rowDateKey = rowDate ? Utilities.formatDate(rowDate, timezone, "yyyy-MM-dd") : "";
    if (rowDateKey === dateKey && String(row[2] || "").trim().toLowerCase() === email) {
      targetIndex = index;
    }
  });
  const rowValues = [
    date,
    resolveReportWeekStart_(payload.reportWeekStart, now),
    userContext.email || "",
    userContext.name || payload.name || "",
    userContext.teamKey || "",
    payload.dayStatus,
    now,
    responseId
  ];
  if (targetIndex >= 0) {
    sheet.getRange(targetIndex + 2, 1, 1, DAILY_CHECKIN_HEADERS.length).setValues([rowValues]);
    rows[targetIndex] = rowValues;
  } else {
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, DAILY_CHECKIN_HEADERS.length).setValues([rowValues]);
    rows.push(rowValues);
  }
  return rows;
}
// 2026-11-06：日次提出状況の全行を読む（保存では1回だけ読んで、書き込みと「その週の提出状況」の両方に使う）
function readDailyCheckinRows_(sheet) {
  const lastRow = sheet.getLastRow();
  return lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, DAILY_CHECKIN_HEADERS.length).getValues() : [];
}

// 2026-11-06：その日の保存に必要なこと（本人の回答か・保存前のSAL状態・消す行）を、直近の行の1回の読み取りでまとめて調べる。
// 以前は assertOwnedResponse_（回答IDの列を全行検索）・readSalStatesForDate_（90日分）・deleteResponseRowsForDate_（全行）で、シートを3回読んでいた。
// その週の行は、その週の月曜日より後に保存されている（未来の週は保存できない）ので、月曜日の前日から読めば足りる。
function readResponseDayRows_(sheet, responseId, dateKey, monday) {
  const result = { found: false, owner: "", salBefore: {}, rowNumbers: [] };
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return result;
  const firstRow = findFirstRecentActivityRow_(sheet, new Date(monday.getTime() - 86400000));
  if (firstRow > lastRow) return result;
  const rows = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, AC.lostReasonDetail + 1).getValues();
  const deletableTypes = ["今週の帯同", "今週の勉強会", "今週の打合せ", "報告のみ", "インバウンドSAL"];
  rows.forEach(function(row, index) {
    if (String(row[AC.responseId] || "").trim() !== responseId) return;
    if (!result.found) {
      result.found = true;
      result.owner = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
    }
    if (weeklyEntryDateKey_(row[AC.date]) !== dateKey) return;
    const activityId = String(row[AC.activityId] || "");
    if (activityId) {
      result.salBefore[activityId] = {
        status: normalizeSalStatus_(row[AC.salStatus], row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true"),
        reason: String(row[AC.lostReason] || ""),
        detail: String(row[AC.lostReasonDetail] || "")
      };
    }
    if (deletableTypes.indexOf(String(row[AC.type] || "").trim()) >= 0) result.rowNumbers.push(firstRow + index);
  });
  return result;
}


// 2026-10-13：セミナー（顧客情報は任意）で、顧客名もSAL進捗も空の行を整理する。
// 同じ予定に入力済みの顧客がいれば空の行は保存しない。いなければ空の行を1つだけ残す（予定そのものの記録として）。
function compactOptionalCustomerDetails_(details) {
  const keyOf = function(item) {
    return String(item.dateTimeStr || "") + "|" + normalizeScheduleDedupKey_(String(item.scheduleName || "").split("｜")[0]);
  };
  const isTarget = function(item) {
    return item && item.type === "今週の打合せ" && isOptionalCustomerTitle_(item.scheduleName);
  };
  const isFilled = function(item) {
    return Boolean(String(item.customerName || "").trim() || String(item.salStatus || "").trim());
  };
  const hasFilled = {};
  (details || []).forEach(function(item) {
    if (isTarget(item) && isFilled(item)) hasFilled[keyOf(item)] = true;
  });
  const keptEmpty = {};
  return (details || []).filter(function(item) {
    if (!isTarget(item) || isFilled(item)) return true;
    const key = keyOf(item);
    if (hasFilled[key] || keptEmpty[key]) return false;
    keptEmpty[key] = true;
    return true;
  });
}
function saveDailyReportDay(formData, currentResponseId, activityDate, dayStatus) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const status = String(dayStatus || "").trim();
    if (DAILY_STATUSES.indexOf(status) < 0) throw new Error("提出状態を選択してください。");
    const now = new Date();
    const ss = getSS_();
    const activitySheet = ensureActivityDataSheet_(ss);
    const dailySheet = ensureDailyCheckinSheet_(ss);
    const userContext = getCurrentUserContext_();
    const monday = resolveReportWeekStart_(formData && formData.reportWeekStart, now);
    const date = toValidDate_(activityDate);
    if (!date) throw new Error("対象日を確認できませんでした。");
    assertProductOtherFilled_(formData && formData.details);   // 行を消す前に確認（途中で失敗してもデータを失わない）
    const timezone = Session.getScriptTimeZone() || "Asia/Tokyo";
    const dateKey = Utilities.formatDate(date, timezone, "yyyy-MM-dd");
    const offset = Math.round((date.getTime() - monday.getTime()) / 86400000);
    if (offset < 0 || offset > 4) throw new Error("選択した日付が報告対象週の月〜金に含まれていません。");
    let responseId = String(currentResponseId || "").trim();
    let salBefore = {};
    if (responseId) {
      // 2026-11-06：本人確認・保存前のSAL状態・消す行を、直近の行の1回の読み取りで調べる（以前はシート全体を3回読んでいた）
      const day = readResponseDayRows_(activitySheet, responseId, dateKey, monday);
      if (day.found) {
        if (day.owner !== userContext.accountId) throw new Error("保存済みの回答を確認できませんでした。前のページから保存し直してください。");
        salBefore = day.salBefore;   // 保存前のSAL状態（変化の記録用）
        deleteSheetRowsDescending_(activitySheet, day.rowNumbers);
      } else {
        // 直近の行に見つからないとき（ふつうは起きない）は、今までどおりシート全体で確かめる
        assertOwnedResponse_(activitySheet, responseId, userContext);
        salBefore = readSalStatesForDate_(activitySheet, responseId, dateKey);
        deleteResponseRowsForDate_(activitySheet, responseId, dateKey);
      }
    } else {
      responseId = Utilities.getUuid();
    }
    // 2026-10-13：AE同席・AE商談・Syncは保存しない（古い画面から送られた場合も）。セミナーの空の顧客行は1つにまとめる
    const details = compactOptionalCustomerDetails_(
      (formData.details || [])
        .filter(item => weeklyEntryDateKey_(item.dateTimeStr) === dateKey)
        .filter(item => !isExcludedScheduleTitle_(item && item.scheduleName))
    );
    const dailyFormData = {
      name: userContext.name || formData.name || "",
      reportWeekStart: Utilities.formatDate(monday, timezone, "yyyy-MM-dd"),
      issues: formData.issues || "",
      device: formData.device || "",   // 2026-11-12：端末（これを渡し忘れて、日ごとの保存では空になっていた）
      details: details.length ? details : [{
        type: "報告のみ",
        dateTimeStr: dateKey,
        scheduleName: status === DAILY_STATUS_OFF ? DAILY_STATUS_OFF : status === DAILY_STATUS_NO_ACTIVITY ? DAILY_STATUS_NO_ACTIVITY : "入力済み"
      }]
    };
    const savedRows = [];
    appendActivityDataV2_(activitySheet, dailyFormData, now, userContext, responseId, savedRows);
    try {
      logSalStatusEventsFromSave_(ss, userContext, now, salBefore, savedRows);
    } catch (logError) { /* 履歴の記録に失敗しても、保存そのものは成功させる */ }
    // 2026-11-11：みずほチームは「みずほ専用」シートにも書く（失敗しても週報の保存は成功させる。エラーはログに残す）
    try {
      syncMizuhoSheet_(savedRows, userContext, { responseId: responseId, dateKey: dateKey });
    } catch (mizuhoError) { console.error("みずほ専用シートへの書き込みに失敗：" + mizuhoError); }
    // 2026-11-06：日次提出状況は1回だけ読み、書き込みと「その週の提出状況」の両方に使う（以前は2回読んでいた）
    const dailyRows = upsertDailyCheckin_(dailySheet, {
      activityDate: dateKey,
      reportWeekStart: dailyFormData.reportWeekStart,
      name: dailyFormData.name,
      dayStatus: status
    }, userContext, responseId, now, readDailyCheckinRows_(dailySheet));
    clearMyReportHistoryCache_(userContext, now);
    return {
      status: "SUCCESS",
      responseId: responseId,
      dailyWeek: buildDailyCheckinWeekData_(dailyFormData.reportWeekStart, userContext, ss, dailyRows)
    };
  } catch (error) {
    return {status: "ERROR", message: error.toString()};
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function submitForm(formData) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ss = getSS_();
    const now = new Date();
    const userContext = getCurrentUserContext_();
    const activityDataSheet = ensureActivityDataSheet_(ss);
    appendActivityDataV2_(activityDataSheet, formData, now, userContext);
    clearMyReportHistoryCache_(userContext, now);
    return "SUCCESS";
  } catch (e) {
    return "ERROR: " + e.toString();
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * 2ページ目で今週の実績を保存する。
 * 戻って修正した場合は同じ回答IDの行を置き換えるため、二重集計にならない。
 */
function saveReportProgress(formData, currentResponseId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ss = getSS_();
    const sheet = ensureActivityDataSheet_(ss);
    const now = new Date();
    const userContext = getCurrentUserContext_();
    let responseId = String(currentResponseId || "").trim();
    if (responseId) {
      assertOwnedResponse_(sheet, responseId, userContext);
      // ★「インバウンドSAL」を追加
      deleteResponseRows_(sheet, responseId, ["今週の帯同", "今週の打合せ", "今週の勉強会", "報告のみ", "インバウンドSAL"]);
    } else {
      responseId = Utilities.getUuid();
    }
    appendActivityDataV2_(sheet, formData, now, userContext, responseId);
    clearMyReportHistoryCache_(userContext, now);
    return { status: "SUCCESS", responseId: responseId };
  } catch (e) {
    return { status: "ERROR", message: e.toString() };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * 3ページ目の「来週の打ち手」を、2ページ目で保存した回答へ追記する。
 * Googleカレンダーの来週予定は表示・Gemini相談専用で、回答データへ保存しない。
 */
function completeReport(responseId, formData) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ss = getSS_();
    const sheet = ensureActivityDataSheet_(ss);
    const now = new Date();
    const userContext = getCurrentUserContext_();
    const id = String(responseId || "").trim();
    if (!id) throw new Error("2ページ目の保存情報を確認できません。前のページから保存し直してください。");
    assertOwnedResponse_(sheet, id, userContext);
    assertMonthlyReviewFilled_(formData);   // 行を消す前に確認（途中で失敗してもデータを失わない）
    deleteResponseRows_(sheet, id, ["来週の打ち手"]);
    appendActivityDataV2_(sheet, formData, now, userContext, id);
    clearMyReportHistoryCache_(userContext, now);
    return { status: "SUCCESS", responseId: id };
  } catch (e) {
    return { status: "ERROR", message: e.toString() };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * 入力1件を「見出し名」をキーにして1行へ変換する。
 * 列順は ACTIVITY_DATA_COLUMNS が決めるため、項目を追加しても列がズレない。
 */
function buildActivityRecord_(item, formData, ctx) {
  const type = item ? String(item.type || "") : "報告のみ";
  const isTaido = type === "今週の帯同";
  const isMtg = type === "今週の打合せ";
  const isStudy = type === "今週の勉強会";
  const isInbound = type === "インバウンドSAL";
  const isFuture = type === "来週のパートナーへのアプローチ計画" || type === "来週の打診予定";
  const isNextAction = type === "来週の打ち手";
  const it = item || {};

  // SAL進捗（帯同・インバウンド・打合せ（展示会/架電））
  let salStatus = "";
  if (isTaido || isInbound || isMtg) salStatus = String(it.salStatus || "").trim();
  if (!salStatus && (isTaido || isInbound) && it.salFlag) salStatus = SAL_STATUS_CONFIRMED;
  if (salStatus && SAL_STATUSES.indexOf(salStatus) < 0) salStatus = "";
  const isClosed = SAL_STATUSES_CLOSED.indexOf(salStatus) >= 0 || salStatus === SAL_STATUS_NO_ANSWER;

  // 活動ID：同じ送信内で重複した場合は採番し直す（展示会の複数顧客が同一IDになるのを防ぐ）
  let activityId = it.activityId ? String(it.activityId) : "";
  if (!activityId || ctx.usedActivityIds[activityId]) activityId = Utilities.getUuid();
  ctx.usedActivityIds[activityId] = true;

  // 2026-11-12：展示会・セミナー（打合せの行）も、提案プロダクトと「事前の勉強会」（きっかけ列）を保存する
  const isEventRow = isMtg && /【\s*(展示会|セミナー)/.test(String(it.scheduleName || ""));
  const hasProducts = isTaido || isEventRow;
  const hasTrigger = isTaido || isEventRow;
  const products = !hasProducts ? "" : Array.isArray(it.proposedProducts) ? it.proposedProducts.join(", ") : String(it.proposedProducts || "");
  // みずほチームの項目（ほかのチームは空のまま）
  const mz = isMizuhoTeam_(ctx.userContext.teamKey);
  const mzHasMpb = products.indexOf(MIZUHO_MPB_PRODUCT) >= 0;
  const mzRank = mz && (isTaido || isMtg || isInbound) && salStatus === SAL_STATUS_CONFIRMED ? mzPick_(it.salRank, MIZUHO_OPTIONS.salRank) : "";

  // 月末の振り返り：その週が「月末の週」のときだけ保存する（対象月は、週から自動で決める）
  const monthTarget = isNextAction ? monthEndTargetOfWeek_(ctx.weekStart) : null;
  const monthlyText = monthTarget ? String(it.monthlyReview || "").trim() : "";

  const rec = {
    version: ACTIVITY_DATA_SCHEMA_VERSION,
    responseId: ctx.responseId,
    answeredAt: ctx.now,
    weekStart: ctx.weekStart,
    name: ctx.userContext.name || formData.name || "",
    type: type,
    date: it.dateTimeStr || "",
    title: it.scheduleName || "",
    salFlag: (isTaido || isInbound) ? isSalCountedStatus_(salStatus) : (isMtg && salStatus ? isSalCountedStatus_(salStatus) : ""),
    dashin: (isMtg || isStudy) && it.dashinFlag ? "提案した" : "",
    agreement: (isMtg || isStudy) ? (it.areaText || "") : "",
    meetingContent: isMtg ? (it.meetingContent || "") : "",
    tools: (isMtg || isFuture) ? (it.tools || "") : "",
    plannedMeasure: "",
    plannedDetail: (isFuture || isNextAction) ? (it.proposalText || it.nextAction || "") : "",
    plannedArea: isFuture ? (it.areaText || "") : "",
    issues: formData.issues || "",
    email: ctx.userContext.email || "",
    team: ctx.userContext.teamKey || "",
    participants: isStudy ? (it.participants || "") : "",
    studyContent: isStudy ? (it.studyContent || "") : "",
    nextAction: isNextAction ? (it.nextAction || it.proposalText || "") : "",
    salStatus: salStatus,
    salUpdatedAt: salStatus ? ctx.now : "",
    activityId: activityId,
    salUpdatedBy: salStatus ? (ctx.userContext.email || "") : "",
    studyUrl: isStudy ? String(it.studyMaterialUrl || "").trim() : "",   // 2026-11-10：勉強会資料URLの入力を復活（任意）
    studyProduct: isStudy ? (it.studyProduct || "") : "",
    reviewTarget: isNextAction ? (it.reviewTargetAction || "") : "",
    reviewStatus: isNextAction ? (it.actionReviewStatus || "") : "",
    reviewReason: isNextAction ? (it.actionReviewReason || "") : "",
    sfName: it.sfLocationName || "",
    sfId: it.sfAccountId || "",
    startAt: it.startAt || "",
    endAt: it.endAt || "",
    lostReason: isClosed ? (it.salLostReason || "") : "",
    lostReasonDetail: isClosed ? (it.salLostReasonDetail || "") : "",
    products: hasProducts ? products : "",
    createdTaido: toNumberOrBlank_(it.createdTaido),
    // 創出SAL数：SAL進捗の状態がある行（帯同・インバウンド・展示会/架電）は、SAL化（調整中・調整済み）なら1。
    // 状態が無い打合せ（パートナー接点）は、画面で入力された「SAL件数」をそのまま保存する。
    createdSal: salStatus ? (isSalCountedStatus_(salStatus) ? 1 : "") : (isMtg ? toCountOrBlank_(it.createdSal) : ""),
    customerName: it.customerName || "",
    weeklyReview: isNextAction ? (it.weeklyReview || "") : "",
    updatedAt: ctx.now,
    triggerId: hasTrigger ? String(it.triggerActivityId || "") : "",
    triggerName: hasTrigger ? String(it.triggerActivityName || "") : "",
    triggerKind: hasTrigger ? String(it.triggerActivityKind || "") : "",
    triggerDate: hasTrigger ? String(it.triggerActivityDate || "") : "",
    monthlyReview: monthlyText,
    monthlyReviewMonth: monthlyText ? monthTarget.monthKey : "",
    productsOther: hasProducts ? productOtherText_(products, it.proposedProductsOther) : "",
    studyProductOther: isStudy ? productOtherText_(it.studyProduct, it.studyProductOther) : "",
    managerJoin: (isStudy || isMtg) && (it.managerJoin === "あり" || it.managerJoin === "なし") ? it.managerJoin : "",
    // 2026-11-11：みずほチームだけの項目（MIZUHO_TEAM_KEY）。値は画面で選択肢から選んだものだけ保存する
    rmName: mz && (isTaido || isMtg) ? mzText_(it.rmName, 100) : "",
    rmTenure: mz && (isTaido || isMtg) ? mzPick_(it.rmTenure, MIZUHO_OPTIONS.rmTenure) : "",
    employeeCount: mz && (isTaido || isMtg || isInbound) ? mzPick_(it.employeeCount, MIZUHO_OPTIONS.employeeCount) : "",
    visitStance: mz && isTaido ? mzPick_(it.visitStance, MIZUHO_OPTIONS.visitStance) : "",
    salRank: mzRank,
    salRankAReason: mzRank === "A" ? mzText_(it.salRankAReason, 1000) : "",
    mpbReason: mz && isTaido && mzHasMpb ? mzText_(it.mpbReason, 1000) : "",
    businessModel: mz && (isTaido || isMtg || isInbound) ? mzPick_(it.businessModel, MIZUHO_OPTIONS.businessModel) : "",
    mpbFreeeSal: mz && isTaido && mzHasMpb && isSalCountedStatus_(salStatus) ? mzPickMany_(it.mpbFreeeSal, MIZUHO_OPTIONS.mpbFreeeSal) : "",
    remarks: mz && isTaido ? mzText_(it.remarks, 2000) : "",
    device: deviceTypeOf_(formData && formData.device),
    salResumeDate: salStatus === SAL_STATUS_PENDING ? salResumeDateOf_(it.salResumeDate) : "",
    salWaitMemo: salStatus === SAL_STATUS_PENDING && it.salResumeDate ? mzText_(it.salWaitMemo, 500) : ""
  };
  return ACTIVITY_DATA_COLUMNS.map(function(col) { return rec[col[0]]; });
}

function appendActivityDataV2_(sheet, formData, now, userContext, responseId, outRows) {
  const effectiveResponseId = responseId || Utilities.getUuid();
  const ctx = {
    now: now,
    userContext: userContext,
    responseId: effectiveResponseId,
    weekStart: resolveReportWeekStart_(formData && formData.reportWeekStart, now),
    usedActivityIds: {}
  };
  const details = formData.details && formData.details.length > 0 ? formData.details : [null];
  const rows = details.map(function(item) { return buildActivityRecord_(item, formData, ctx); });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, ACTIVITY_DATA_HEADERS.length).setValues(rows);
  if (outRows) rows.forEach(function(row) { outRows.push(row); });
  return effectiveResponseId;
}

// ==========================================================================
// ■ みずほチームの項目と「みずほ専用」シート（2026-11-11）
//   チャネルキーが mizuho の人だけ、画面に追加の入力欄が出る（js_input の「■ みずほチームの入力欄」）。
//   保存の流れ：週報 → 活動報告データ_v2（63列目〜：RM・RM社歴…備考欄）→「みずほ専用」シート（下の MIZUHO_SHEET_HEADERS の順）
//   「みずほ専用」シートの場所：スクリプトプロパティ MIZUHO_SPREADSHEET_ID（新しいスプシのID）。
//     未設定のときは、このアプリのスプシ（活動報告データ_v2 と同じ）に「みずほ専用」タブを作って書く。
//   1行＝1つの活動（展示会は顧客ごと）。活動IDで探して、あれば上書き・なければ追加。
//   アプリが書くのは、MIZUHO_MANUAL_HEADERS 以外の列だけ（MPB成約・その後対応などの手入力の列は上書きしない）。
// ==========================================================================
const MIZUHO_TEAM_KEY = "mizuho";
const MIZUHO_SHEET_NAME = "みずほ専用";
const MIZUHO_SPREADSHEET_PROPERTY = "MIZUHO_SPREADSHEET_ID";
const MIZUHO_MPB_PRODUCT = "MPB（みずほ）";
const MIZUHO_BPAAS_PRODUCT = "BPaaS";
// 選択肢（画面の js_input の MIZUHO_OPTIONS と同じにすること）
const MIZUHO_OPTIONS = {
  rmTenure: ["1〜5", "6〜10", "11〜20", "20〜"],
  employeeCount: ["1-50", "51-100", "101-200", "201-300", "301以上"],
  visitStance: ["みずほとして商談(MPB起点)", "みずほとして商談(DX起点)", "フリーとして同行商談"],
  salRank: ["A", "B", "C"],
  businessModel: ["BtoB", "BtoC"],
  mpbFreeeSal: ["口座振替", "カード"]
};
// 「みずほ専用」シートの列（この順で並ぶ）。最後の3列はアプリ用（行を探す・区別するため）
const MIZUHO_SHEET_HEADERS = [
  "ID", "帯同日付", "担当", "対応部店", "RM", "RM社歴", "得意先", "従業員数", "みずほ起点", "SAL結果",
  "SALランク（推進側）", "ランクAの理由", "SAL×な理由", "提案プロダクト", "HR BPaaS提案", "HR BPaaS SAL",
  "MPB提案", "MPB成約", "MPB導入理由", "MPB失注理由", "ビジネスモデル", "MPB×freee連携SAL", "備考欄",
  "その後対応", "対応事項（ネクストアクション）", "SAL日程調整", "日程提示",
  "活動区分", "回答ID", "最終更新日時"
];
// 推進の人が手で入れる列（アプリは書かない・消さない）
const MIZUHO_MANUAL_HEADERS = ["MPB成約", "その後対応", "対応事項（ネクストアクション）", "SAL日程調整", "日程提示"];

function isMizuhoTeam_(teamKey) {
  return String(teamKey || "").trim().toLowerCase() === MIZUHO_TEAM_KEY;
}
function mzText_(value, maxLength) {
  return String(value == null ? "" : value).replace(/\r/g, "").trim().slice(0, maxLength || 1000);
}
function mzPick_(value, options) {
  const text = String(value == null ? "" : value).trim();
  return options.indexOf(text) >= 0 ? text : "";
}
function mzPickMany_(value, options) {
  const list = Array.isArray(value) ? value : String(value == null ? "" : value).split(/[,、]\s*/);
  return options.filter(function(option) { return list.map(function(v) { return String(v).trim(); }).indexOf(option) >= 0; }).join(", ");
}

function getMizuhoSheet_() {
  const id = String(PropertiesService.getScriptProperties().getProperty(MIZUHO_SPREADSHEET_PROPERTY) || "").trim();
  const ss = id ? SpreadsheetApp.openById(id) : getSS_();
  let sheet = ss.getSheetByName(MIZUHO_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(MIZUHO_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, MIZUHO_SHEET_HEADERS.length).setValues([MIZUHO_SHEET_HEADERS]);
    sheet.setFrozenRows(1);
    return sheet;
  }
  if (sheet.getMaxColumns() < MIZUHO_SHEET_HEADERS.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), MIZUHO_SHEET_HEADERS.length - sheet.getMaxColumns());
  }
  const current = sheet.getRange(1, 1, 1, MIZUHO_SHEET_HEADERS.length).getDisplayValues()[0];
  const mismatches = [];
  MIZUHO_SHEET_HEADERS.forEach(function(header, i) {
    if (!current[i]) sheet.getRange(1, i + 1).setValue(header);
    else if (String(current[i]).trim() !== header) mismatches.push((i + 1) + "列目：想定「" + header + "」／実際「" + current[i] + "」");
  });
  if (mismatches.length) throw new Error(MIZUHO_SHEET_NAME + " の見出しが想定と異なります（列を並べ替えないでください）。" + mismatches.join("、"));
  return sheet;
}

// 活動報告データ_v2 の1行 → 「みずほ専用」の1行（手入力の列は null＝書かない）
function mizuhoSheetValuesOf_(row) {
  const type = String(row[AC.type] || "");
  const isTaido = type === "今週の帯同";
  const products = String(row[AC.products] || "");
  const status = String(row[AC.salStatus] || "");
  const closed = SAL_STATUSES_CLOSED.indexOf(status) >= 0 || status === SAL_STATUS_NO_ANSWER;
  const reason = String(row[AC.lostReason] || "");
  const reasonText = reason ? reason + (row[AC.lostReasonDetail] ? "：" + row[AC.lostReasonDetail] : "") : "";
  const hasBpaas = products.split(/,\s*/).indexOf(MIZUHO_BPAAS_PRODUCT) >= 0;
  const hasMpb = products.indexOf(MIZUHO_MPB_PRODUCT) >= 0;
  const productText = products + (row[AC.productsOther] ? "（" + row[AC.productsOther] + "）" : "");
  const values = {
    "ID": String(row[AC.activityId] || ""),
    "帯同日付": weeklyEntryDateKey_(row[AC.date]),
    "担当": String(row[AC.name] || ""),
    "対応部店": String(row[AC.sfName] || ""),
    "RM": String(row[AC.rmName] || ""),
    "RM社歴": String(row[AC.rmTenure] || ""),
    "得意先": String(row[AC.customerName] || ""),
    "従業員数": String(row[AC.employeeCount] || ""),
    "みずほ起点": String(row[AC.visitStance] || ""),
    "SAL結果": status,
    "SALランク（推進側）": String(row[AC.salRank] || ""),
    "ランクAの理由": String(row[AC.salRankAReason] || ""),
    "SAL×な理由": closed ? reasonText : "",
    "提案プロダクト": productText,
    // BPaaS：提案ありなら「あり」。SALは 調整済み＝あり／調整中＝空白／終了＝×
    "HR BPaaS提案": isTaido ? (hasBpaas ? "あり" : "なし") : "",
    "HR BPaaS SAL": hasBpaas ? (status === SAL_STATUS_CONFIRMED ? "あり" : closed ? "×" : "") : "",
    "MPB提案": isTaido ? (hasMpb ? "あり" : "なし") : "",
    "MPB導入理由": String(row[AC.mpbReason] || ""),
    "MPB失注理由": hasMpb && closed ? reasonText : "",
    "ビジネスモデル": String(row[AC.businessModel] || ""),
    "MPB×freee連携SAL": String(row[AC.mpbFreeeSal] || ""),
    "備考欄": String(row[AC.remarks] || ""),
    "活動区分": type,
    "回答ID": String(row[AC.responseId] || ""),
    "最終更新日時": new Date()
  };
  return MIZUHO_SHEET_HEADERS.map(function(header) {
    return MIZUHO_MANUAL_HEADERS.indexOf(header) >= 0 ? null : (values[header] === undefined ? "" : values[header]);
  });
}

/**
 * 保存した行を「みずほ専用」シートに反映する（みずほチームのときだけ）。
 * scope（日別の保存のとき）：{responseId, dateKey}。その日に前はあって今回なくなった活動の行は消す。
 */
function syncMizuhoSheet_(savedRows, userContext, scope) {
  if (!isMizuhoTeam_(userContext && userContext.teamKey)) return;
  const types = ["今週の帯同", "今週の打合せ", "インバウンドSAL"];
  const rows = (savedRows || []).filter(function(row) { return types.indexOf(String(row[AC.type] || "")) >= 0 && row[AC.activityId]; });
  if (!rows.length && !scope) return;
  const sheet = getMizuhoSheet_();
  const width = MIZUHO_SHEET_HEADERS.length;
  const col = function(header) { return MIZUHO_SHEET_HEADERS.indexOf(header); };
  const lastRow = sheet.getLastRow();
  const existing = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, width).getDisplayValues() : [];
  const rowById = {};
  existing.forEach(function(r, i) { if (r[0]) rowById[String(r[0]).trim()] = i + 2; });

  // その日の保存で消えた活動の行を消す（下から）
  if (scope && scope.responseId && scope.dateKey) {
    const keep = {};
    rows.forEach(function(row) { keep[String(row[AC.activityId])] = true; });
    const toDelete = [];
    existing.forEach(function(r, i) {
      const sameDay = String(r[col("回答ID")]).trim() === scope.responseId && String(r[col("帯同日付")]).replace(/\//g, "-").indexOf(scope.dateKey) === 0;
      if (sameDay && !keep[String(r[0]).trim()]) toDelete.push(i + 2);
    });
    toDelete.sort(function(a, b) { return b - a; }).forEach(function(n) { sheet.deleteRow(n); });
    if (toDelete.length) {   // 行番号がずれたので読み直す
      const last = sheet.getLastRow();
      const again = last > 1 ? sheet.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
      Object.keys(rowById).forEach(function(k) { delete rowById[k]; });
      again.forEach(function(r, i) { if (r[0]) rowById[String(r[0]).trim()] = i + 2; });
    }
  }

  const appends = [];
  rows.forEach(function(row) {
    const values = mizuhoSheetValuesOf_(row);
    const rowNumber = rowById[String(row[AC.activityId])];
    if (!rowNumber) {
      appends.push(values.map(function(v) { return v === null ? "" : v; }));
      return;
    }
    // 手入力の列（null）をまたがないように、続いている列ごとに書く
    let start = -1;
    for (let i = 0; i <= width; i++) {
      const writable = i < width && values[i] !== null;
      if (writable && start < 0) start = i;
      if (!writable && start >= 0) {
        sheet.getRange(rowNumber, start + 1, 1, i - start).setValues([values.slice(start, i)]);
        start = -1;
      }
    }
  });
  if (appends.length) sheet.getRange(sheet.getLastRow() + 1, 1, appends.length, width).setValues(appends);
}

/**
 * 【確認用】エディタで実行 → 「みずほ専用」シートの場所と見出しを確かめる（なければ作る）
 */
function checkMizuhoSheet() {
  const sheet = getMizuhoSheet_();
  const text = "OK：" + sheet.getParent().getName() + " の「" + MIZUHO_SHEET_NAME + "」（" + (sheet.getLastRow() - 1) + "行）" + sheet.getParent().getUrl();
  console.log(text);
  return text;
}

// ==========================================================================
// ■SECTION 8. SF拠点の候補と検索
//   帯同・打合せ・勉強会に紐づけるSF拠点を決める部分です。マスタは別スプレッドシート（SF_LOCATION_SPREADSHEET_ID）で、
//   読み込みはキャッシュします。候補は①自分の過去の入力（略称も学習）②予定名の銀行名・支店名の一致、の順で出します。
// ==========================================================================

function appendSfLocationsFromSheet_(sheetName, seen, locations) {
  if (!sheetName) return;
  const sheet = SpreadsheetApp.openById(SF_LOCATION_SPREADSHEET_ID).getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 3) return;


  // 「取引先名」「取引先ID」「本部」列をヘッダーから動的に検出（列位置を決め打ちにしない）
  const headerRows = sheet.getRange(1, 1, 2, sheet.getLastColumn()).getDisplayValues();
  let nameCol = -1, idCol = -1, headOfficeCol = -1;
  headerRows.forEach(row => {
    row.forEach((cell, index) => {
      const label = String(cell || "").replace(/[\s ]/g, "");
      if (label.indexOf("取引先名") >= 0 && nameCol < 0) nameCol = index;
      if ((label.indexOf("取引先ID") >= 0 || label.indexOf("取引先ＩＤ") >= 0) && idCol < 0) idCol = index;
      if (label === "本部" && headOfficeCol < 0) headOfficeCol = index; // 無いシートでは使わない
    });
  });
  if (nameCol < 0) nameCol = 1; // 見つからない場合は従来どおりB列
  if (idCol < 0) idCol = 2;    // 見つからない場合は従来どおりC列


  const lastCol = Math.max(nameCol, idCol, headOfficeCol) + 1;
  const rows = sheet.getRange(3, 1, sheet.getLastRow() - 2, lastCol).getDisplayValues();
  rows.forEach(row => {
    const name = String(row[nameCol] || "").replace(/[​-‍﻿]/g, "").trim();
    const id = String(row[idCol] || "").trim();
    if (!name) return;
    const dedupeKey = name + "|" + id; // IDだけで重複判定しない（列ズレ等でID値がかぶっても名前が違う拠点は残す）
    if (seen[dedupeKey]) return;
    seen[dedupeKey] = true;
    const primary = name.split(/[_＿]/)[0].trim();
    const isHeadOffice = headOfficeCol >= 0 &&
      /^(true|✓|○|レ|チェック済)$/i.test(String(row[headOfficeCol] || "").trim());
    locations.push({
      name:name, id:id, isHeadOffice:isHeadOffice,
      normalized:normalizeSfLocationText_(name), primary:normalizeSfLocationText_(primary)
    });
  });
}

// SF拠点マスタはチャネルごとの別スプレッドシートで、検索のたびに全行を読むと数秒かかる。
// 全員共通のデータなので、スクリプトキャッシュに6時間置く（マスタを更新した直後は clearSfLocationCache() を実行）。
const SF_LOCATION_CACHE_SECONDS = 21600;

const SF_LOCATION_CACHE_CHUNK = 30000;  // 1キー100KBの上限に収まるよう、日本語（3バイト）でも安全な長さに分割

function sfLocationFromCompact_(row) {
  const name = String(row[0] || "");
  return {
    name: name, id: String(row[1] || ""), isHeadOffice: Boolean(row[2]),
    normalized: normalizeSfLocationText_(name),
    primary: normalizeSfLocationText_(name.split(/[_＿]/)[0].trim())
  };
}

function loadSfLocationsCached_(sheetName) {
  const cache = CacheService.getScriptCache();
  const base = "sfMaster:v1:" + sheetName;
  try {
    const count = Number(cache.get(base + ":n") || 0);
    if (count > 0) {
      const keys = [];
      for (let i = 0; i < count; i++) keys.push(base + ":" + i);
      const parts = cache.getAll(keys);
      if (keys.every(function(k) { return parts[k] !== undefined && parts[k] !== null; })) {
        return JSON.parse(keys.map(function(k) { return parts[k]; }).join("")).map(sfLocationFromCompact_);
      }
    }
  } catch (e) { /* キャッシュが壊れていたら読み直す */ }
  const seen = {};
  const locations = [];
  appendSfLocationsFromSheet_(sheetName, seen, locations);
  try {
    const json = JSON.stringify(locations.map(function(l) { return [l.name, l.id, l.isHeadOffice ? 1 : 0]; }));
    const entries = {};
    let n = 0;
    for (let pos = 0; pos < json.length; pos += SF_LOCATION_CACHE_CHUNK) {
      entries[base + ":" + n] = json.slice(pos, pos + SF_LOCATION_CACHE_CHUNK);
      n++;
    }
    entries[base + ":n"] = String(n);
    cache.putAll(entries, SF_LOCATION_CACHE_SECONDS);
  } catch (e) { /* キャッシュできなくても検索自体は動く */ }
  return locations;
}

// SF拠点マスタ・略称シートの更新後に1回実行すると、すぐに最新の拠点が候補に出る
function clearSfLocationCache() {
  const cache = CacheService.getScriptCache();
  const keys = [SF_ABBREVIATION_CACHE_KEY];   // 2026-11-06：略称シートのキャッシュも消す
  Object.keys(SF_LOCATION_SHEET_BY_TEAM).forEach(function(teamKey) {
    const base = "sfMaster:v1:" + SF_LOCATION_SHEET_BY_TEAM[teamKey];
    keys.push(base + ":n");
    for (let i = 0; i < 40; i++) keys.push(base + ":" + i);
  });
  cache.removeAll(keys);
  return "SF拠点マスタ・略称シートのキャッシュを消しました。";
}

function getSalesforceLocationMaster_(givenUserContext) {
  const userContext = givenUserContext || getCurrentUserContext_();
  // 自分のチャネル + メンバー管理で登録した追加チャネル、をすべて対象にする
  const teamKeys = [userContext.teamKey || ""].concat(userContext.extraLocationChannels || []);
  const seen = {};
  const locations = [];
  const sheetNames = [];
  teamKeys.forEach(function(teamKey) {
    const sheetName = SF_LOCATION_SHEET_BY_TEAM[teamKey || ""];
    if (!sheetName || sheetNames.indexOf(sheetName) >= 0) return; // 重複シート回避
    sheetNames.push(sheetName);
    loadSfLocationsCached_(sheetName).forEach(function(location) {
      const key = location.name + "|" + location.id;
      if (seen[key]) return;
      seen[key] = true;
      locations.push(location);
    });
  });
  return {
    teamKey: teamKeys.join("+"),
    sheetName: sheetNames.join(" / "),
    locations: locations
  };
}

/**
 * SF拠点検索用のテキスト正規化関数（全角半角・空白・小文字化）
 */
function normalizeSfLocationText_(text) {
  if (!text) return "";
  return String(text)
    .normalize("NFKC")
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, function(s) {
      return String.fromCharCode(s.charCodeAt(0) - 0xFEE0);
    })
    .replace(/[\s ]+/g, "")
    .toLowerCase();
}

// 予定名から「過去に同じ予定名で選んだ拠点」と「予定名に含まれる銀行名・支店名と一致する拠点」を、まとめて予測する。
// 画面（入力ページ）は予定名の一覧を1回で渡し、予定名ごとの候補を受け取る。
function sfHistoryKey_(title) {
  return normalizeSfLocationText_(
    String(title || "")
      .replace(/^\s*\[[^\]]*\]\s*/, "")   // 先頭の [10:00] を除く
      .split("｜")[0]                          // 展示会・架電の「｜顧客名」を除く
  );
}

// 予定名の「固有の言葉」を取り出す（「77ds」「TIH」など略称も、過去に選んだ拠点から学習できるようにする）
const SF_TITLE_STOP_WORDS = ["打合せ", "打ち合わせ", "打ちあわせ", "帯同", "同行", "勉強会", "展示会", "セミナー", "移動", "会食", "定例", "定例会", "mtg", "sync", "様", "さん", "支店", "本部", "営業部", "株式会社", "銀行"];

function sfTitleTokens_(title) {
  const body = normalizeSfTitleBody_(title).replace(/【[^】]*】/g, " ");
  const seen = {};
  return body.split(/[\s_＿、,・\/()（）\-　]+/)
    .map(function(t) { return t.trim(); })
    .filter(function(t) {
      if (t.length < 2 || SF_TITLE_STOP_WORDS.indexOf(t) >= 0 || seen[t]) return false;
      seen[t] = true;
      return true;
    });
}

function normalizeSfTitleBody_(title) {
  return String(title || "")
    .replace(/^\s*\[[^\]]*\]\s*/, "")   // 先頭の [10:00] を除く
    .split("｜")[0]                          // 展示会・架電の「｜顧客名」を除く
    .normalize("NFKC")
    .toLowerCase();
}

// 自分の直近半年の入力から「予定名 → 選んだ拠点」を学習する（同じ予定名／予定名の言葉）
// 2026-11-06：recent（過去に選んだ拠点を、新しい順に最大 SF_RECENT_LIMIT 件）も返す。入力ページで、候補とは別にいつも表示する
function loadSfHistory_(userContext) {
  const empty = { exact: {}, tokens: {}, recent: [] };
  const sheet = ensureActivityDataSheet_(getSS_());
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return empty;
  const since = new Date(Date.now() - 180 * 86400000);
  const firstRow = findFirstActivityRowBySubmittedAt_(sheet, since);
  if (firstRow > lastRow) return empty;
  const rows = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, AC.sfId + 1).getValues();
  const exact = {};
  const tokens = {};
  const recent = {};
  rows.forEach(function(row) {
    const accountId = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
    if (accountId !== userContext.accountId) return;
    const name = String(row[AC.sfName] || "").trim();
    const id = String(row[AC.sfId] || "").trim();
    if (!name) return;
    const at = toValidDate_(row[AC.answeredAt]);
    const when = at ? at.getTime() : 0;
    const sfKey = name + "|" + id;
    const add = function(map, key) {
      if (!key) return;
      const bucket = map[key] || (map[key] = {});
      const entry = bucket[sfKey] || (bucket[sfKey] = { name: name, id: id, count: 0, last: 0 });
      entry.count++;
      entry.last = Math.max(entry.last, when);
    };
    add(exact, sfHistoryKey_(row[AC.title]));
    sfTitleTokens_(row[AC.title]).forEach(function(token) { add(tokens, token); });
    const used = recent[sfKey] || (recent[sfKey] = { name: name, id: id, count: 0, last: 0 });
    used.count++;
    used.last = Math.max(used.last, when);
  });
  return {
    exact: exact,
    tokens: tokens,
    recent: Object.keys(recent).map(function(k) { return recent[k]; })
      .sort(function(a, b) { return b.last - a.last || b.count - a.count; })
      .slice(0, SF_RECENT_LIMIT)
  };
}

function suggestSalesforceLocationsForSchedules(titles) {
  const list = (titles || []).map(function(t) { return String(t || ""); }).filter(Boolean).slice(0, 80);
  const master = getSalesforceLocationMaster_();
  const profiles = master.locations.map(sfLocationProfile_);
  const validIds = {};
  master.locations.forEach(function(l) { validIds[l.name + "|" + l.id] = true; });
  let history = { exact: {}, tokens: {} };
  try { history = loadSfHistoryCached_(getCurrentUserContext_()); } catch (e) { /* 履歴が読めなくても、予定名からの予測は返す */ }
  const suggestions = {};
  list.forEach(function(title) {
    const picked = [];
    const seen = {};
    const push = function(name, id, fromHistory) {
      if (seen[name]) return;
      seen[name] = true;
      const item = { name: name, id: id };
      if (fromHistory) item.fromHistory = true;
      picked.push(item);
    };
    // 1) 同じ予定名で過去に選んだ拠点（回数が多い・新しい順）
    const exactBucket = history.exact[sfHistoryKey_(title)] || {};
    Object.keys(exactBucket).map(function(k) { return exactBucket[k]; })
      .filter(function(h) { return validIds[h.name + "|" + h.id]; })
      .sort(function(a, b) { return b.count - a.count || b.last - a.last; })
      .forEach(function(h) { push(h.name, h.id, true); });
    // 2) 予定名の言葉（略称など）から、過去に選んだ拠点を投票で決める
    const votes = {};
    sfTitleTokens_(title).forEach(function(token) {
      const bucket = history.tokens[token];
      if (!bucket) return;
      const total = Object.keys(bucket).reduce(function(sum, k) { return sum + bucket[k].count; }, 0);
      Object.keys(bucket).forEach(function(k) {
        const h = bucket[k];
        if (!validIds[h.name + "|" + h.id]) return;
        const v = votes[k] || (votes[k] = { h: h, score: 0 });
        v.score += h.count / total;
      });
    });
    Object.keys(votes).map(function(k) { return votes[k]; })
      .sort(function(a, b) { return b.score - a.score || b.h.last - a.h.last; })
      .forEach(function(v) { push(v.h.name, v.h.id, true); });
    // 3) 予定名に含まれる銀行名・支店名と、マスタの拠点名との一致
    rankSalesforceLocations_(master.locations, "", title, 8, profiles).forEach(function(l) { push(l.name, l.id, false); });
    suggestions[title] = picked.slice(0, 8);
  });
  return { suggestions: suggestions, sheetName: master.sheetName };
}

// ==========================================================================
// 2026-11-06：SF拠点の候補を、画面の中で計算するためのデータ（入力ページを開いたときに1回だけ呼ぶ）
//   以前は、予定カードを描くたび・検索のたびにサーバーへ問い合わせていたため、候補が出るまで数秒かかっていた。
//   ここで「拠点マスタ・自分の過去の選択・略称シート」をまとめて渡し、候補の計算は js_input の SECTION 6 で行う。
//   略称シート：このスプレッドシートの中のシート（列：A チャネル／B 略称／C 紐づけるキーワード）。シート名ではなく gid で探す。
//     チャネルが空欄の行は、全チャネル共通として扱う。1時間キャッシュ（すぐ反映したいときは clearSfLocationCache を実行）。
// ==========================================================================
const SF_ABBREVIATION_SHEET_GID = 1745756014;   // 略称シートの URL の「gid=」の数字
const SF_ABBREVIATION_CACHE_KEY = "sfAbbr:v1";
const SF_ABBREVIATION_CACHE_SECONDS = 3600;
const SF_HISTORY_CACHE_SECONDS = 21600;          // 自分の過去の選択（保存するたびに消える）
const SF_RECENT_LIMIT = 30;                      // 「過去に選んだ拠点」に出す最大件数

function getSfLocationBundle() {
  const userContext = getCurrentUserContext_();
  const master = getSalesforceLocationMaster_(userContext);
  const teamKeys = [userContext.teamKey || ""].concat(userContext.extraLocationChannels || [])
    .map(function(key) { return String(key || "").trim().toLowerCase(); });
  let history = { exact: {}, tokens: {}, recent: [] };
  try { history = loadSfHistoryCached_(userContext); } catch (e) { /* 履歴が読めなくても、マスタと略称からの候補は出す */ }
  let abbreviations = [];
  try {
    abbreviations = loadSfAbbreviationsAll_()
      .filter(function(r) { return !r[0] || teamKeys.indexOf(r[0]) >= 0; })
      .map(function(r) { return [r[1], r[2]]; });
  } catch (e) { /* 略称シートが読めなくても、ほかの候補は出す */ }
  return {
    sheetName: master.sheetName,
    locations: master.locations.map(function(l) { return [l.name, l.id, l.isHeadOffice ? 1 : 0]; }),
    history: history,
    abbreviations: abbreviations
  };
}

function sfHistoryCacheKey_(userContext) { return "sfHistory:v1:" + userContext.accountId; }

// 自分の過去の選択（loadSfHistory_ の結果）を、本人用のキャッシュに置く。保存すると clearMyReportHistoryCache_ で消える
function loadSfHistoryCached_(userContext) {
  const cache = CacheService.getUserCache();
  const key = sfHistoryCacheKey_(userContext);
  const cached = cache.get(key);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* 読み直す */ }
  }
  const history = loadSfHistory_(userContext);
  try {
    const json = JSON.stringify(history);
    if (Utilities.newBlob(json).getBytes().length < 95000) cache.put(key, json, SF_HISTORY_CACHE_SECONDS);
  } catch (e) { /* キャッシュできなくても動く */ }
  return history;
}

// 略称シートの全行を [チャネル(小文字), 略称, キーワード] で返す（全員共通なので、スクリプトのキャッシュに1時間置く）
function loadSfAbbreviationsAll_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(SF_ABBREVIATION_CACHE_KEY);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* 読み直す */ }
  }
  const sheet = getSS_().getSheets().filter(function(s) { return s.getSheetId() === SF_ABBREVIATION_SHEET_GID; })[0];
  const list = [];
  if (sheet && sheet.getLastRow() >= 2) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getDisplayValues().forEach(function(r) {
      const channel = String(r[0] || "").trim().toLowerCase();
      const abbr = String(r[1] || "").trim();
      const keyword = String(r[2] || "").trim();
      if (!abbr || !keyword) return;
      list.push([channel, abbr, keyword]);
    });
  }
  try {
    const json = JSON.stringify(list);
    if (Utilities.newBlob(json).getBytes().length < 95000) cache.put(SF_ABBREVIATION_CACHE_KEY, json, SF_ABBREVIATION_CACHE_SECONDS);
  } catch (e) { /* キャッシュできなくても動く */ }
  return list;
}

function searchSalesforceLocations(query, scheduleTitle, limit) {
  const master = getSalesforceLocationMaster_();
  return {
    teamKey: master.teamKey,
    sheetName: master.sheetName,
    locations: rankSalesforceLocations_(master.locations, query, scheduleTitle, limit)
  };
}

function sfUniqueAliases_(values) {
  const seen = {};
  return (values || []).filter(alias => {
    if (!alias || alias.length < 2 || seen[alias]) return false;
    seen[alias] = true;
    return true;
  });
}

function sfLocationProfile_(location) {
  const segments = String(location.name || "").split(/[_＿]/).map(normalizeSfLocationText_).filter(Boolean);
  const primary = segments[0] || location.primary || "";
  const withoutCorporation = primary.replace(/^株式会社/, "").replace(/株式会社$/, "");
  const withoutFinanceType = withoutCorporation.replace(/(?:銀行|信用金庫|信用組合|労働金庫|農業協同組合)$/, "");
  const primaryAliases = sfUniqueAliases_([primary, withoutCorporation, withoutFinanceType]);
  const branchAliases = sfUniqueAliases_(segments.slice(1).reduce((aliases, segment) => {
    aliases.push(segment);
    aliases.push(segment.replace(/(?:支店|営業部|本店|出張所|支社|営業所|センター)$/, ""));
    return aliases;
  }, []));
  return {location:location, primaryAliases:primaryAliases, branchAliases:branchAliases};
}

function rankSalesforceLocations_(locations, query, scheduleTitle, limit, precomputedProfiles) {
  const rawQuery = String(query == null ? "" : query).normalize("NFKC").trim();
  const queryTerms = rawQuery.split(/[\s ]+/).map(normalizeSfLocationText_).filter(Boolean);
  const q = normalizeSfLocationText_(query);
  const schedule = normalizeSfLocationText_(scheduleTitle);
  const maxItems = Math.max(1, Math.min(Number(limit) || 8, 20));


  function deduplicateLocations_(items) {
    const seen = {};
    return (items || []).filter(item => {
      const key = normalizeSfLocationText_(item.location.name);
      if (!key || seen[key]) return false;
      seen[key] = true;
      return true;
    });
  }


  const profiles = precomputedProfiles || (locations || []).map(sfLocationProfile_);


  // === 複数キーワード検索（例:「高知 本部」「阿波 徳島」など） ===
  if (queryTerms.length > 1) {
    const isHeadOfficeQuery = queryTerms.some(t => /^(本部|本店|親|親拠点|統括)$/.test(t));
    const mainTerms = queryTerms.filter(t => !/^(本部|本店|親|親拠点|統括)$/.test(t));


    const matched = profiles.map(profile => {
      const loc = profile.location;
      const mainMatch = mainTerms.every(term =>
        profile.primaryAliases.some(a => a.indexOf(term) >= 0) ||
        profile.branchAliases.some(a => a.indexOf(term) >= 0) ||
        loc.normalized.indexOf(term) >= 0
      );
      if (!mainMatch) return null;


      let score = 10000;
      if (isHeadOfficeQuery) {
        if (loc.isHeadOffice || /本部|本店/.test(loc.name) || profile.branchAliases.length === 0) {
          score += 50000;
        }
      }
      return {location: loc, score: score};
    }).filter(Boolean);


    if (matched.length) {
      return deduplicateLocations_(matched)
        .sort((a, b) => b.score - a.score || a.location.name.localeCompare(b.location.name, "ja"))
        .slice(0, maxItems)
        .map(item => ({name: item.location.name, id: item.location.id}));
    }
  }


  // === 予定名からの自動予測 ===
  if (!q && schedule) {
    const preciseScheduleMatches = profiles.map(profile => {
      const bankAlias = profile.primaryAliases.filter(alias => schedule.indexOf(alias) >= 0).sort((a, b) => b.length - a.length)[0];
      const branchAlias = profile.branchAliases.filter(alias => schedule.indexOf(alias) >= 0).sort((a, b) => b.length - a.length)[0];
      if (!bankAlias || !branchAlias) return null;
      return {location:profile.location, score:bankAlias.length * 100 + branchAlias.length};
    }).filter(Boolean);


    if (preciseScheduleMatches.length) {
      const bestScore = Math.max.apply(null, preciseScheduleMatches.map(item => item.score));
      return deduplicateLocations_(preciseScheduleMatches.filter(item => item.score === bestScore))
        .sort((a, b) => a.location.name.localeCompare(b.location.name, "ja"))
        .slice(0, maxItems)
        .map(item => ({name:item.location.name, id:item.location.id}));
    }


    const bankOnlyMatches = profiles.map(profile => {
      const bankAlias = profile.primaryAliases.filter(alias => schedule.indexOf(alias) >= 0).sort((a, b) => b.length - a.length)[0];
      if (!bankAlias) return null;
      return {location:profile.location, score:(profile.location.isHeadOffice ? 100000 : 0) + bankAlias.length};
    }).filter(Boolean);


    if (bankOnlyMatches.length) {
      return deduplicateLocations_(bankOnlyMatches)
        .sort((a, b) => b.score - a.score || a.location.name.localeCompare(b.location.name, "ja"))
        .slice(0, maxItems)
        .map(item => ({name:item.location.name, id:item.location.id}));
    }
  }


  // === 単一キーワード検索 ===
  return profiles.map(profile => {
    const location = profile.location;
    let score = 0;
    if (q) {
      if (location.normalized === q) score += 20000;
      else if (location.primary === q) score += 18000;
      else if (location.normalized.indexOf(q) >= 0) score += 12000 - location.normalized.indexOf(q);
      else if (location.primary.indexOf(q) >= 0) score += 11000 - location.primary.indexOf(q);
      else if (q.indexOf(location.primary) >= 0 && location.primary.length >= 2) score += 9000 + location.primary.length;
      else return null;
    }
    if (score === 0) return null;
    return {name:location.name, id:location.id, score:score};
  }).filter(Boolean)
    .sort((a, b) => b.score - a.score || a.name.localeCompare(b.name, "ja"))
    .slice(0, maxItems)
    .map(item => ({name:item.name, id:item.id}));
}

// ==========================================================================
// ■SECTION 9. きっかけ活動（帯同）
//   帯同のきっかけになった予定（勉強会・打合せ等）を、自分が報告した過去の予定から選べます（任意）。
//   画面で①種類（【】のタグ。画面側の TRIGGER_KIND_OPTIONS の固定6個）を選ぶ→②前週〜帯同の日の該当予定から選ぶ。それより前は③予定名で検索します。
//   除外する種類は TRIGGER_EXCLUDED_KINDS、期間は TRIGGER_FETCH_DAYS / TRIGGER_SEARCH_DAYS。
//   activityKindOf_ は予定名の【タグ】から「勉強会」「打合せ」などの種類を決める共通の部品です。
// ==========================================================================

// 画面の流れ：帯同カードで「種類（【】のタグ）」を選ぶ → 前週〜帯同の日の該当予定が並ぶ → 選ぶ。
//   それより前の予定は、予定名で検索（searchTriggerActivities）。どちらも「自分が報告した予定」が対象。
// 候補に出さない種類（これ以外は【】のタグごとに選べる）。「移動」は紐づけ先になりにくいので除外
const TRIGGER_EXCLUDED_KINDS = ["帯同", "移動", "AE同席", "Sync"];

const TRIGGER_FETCH_DAYS = 70;  // 画面を開いたときに渡す、過去の予定の期間（画面側で「前週〜帯同の日」に絞る）

const TRIGGER_SEARCH_DAYS = 400;  // 名前で検索するときに遡る期間

const TRIGGER_SEARCH_LIMIT = 15;  // 検索結果の最大件数

function triggerKindOf_(type, title) {
  const tag = (String(title || "").match(/【([^】]+)】/) || [])[1] || "";
  if (type === "今週の帯同" && /AE同席/.test(tag)) return "AE同席";
  return activityKindOf_(type, title);
}

function triggerCacheKey_(userContext) { return "triggerCandidates:v2:" + userContext.accountId; }

// 自分が報告した予定（勉強会・打合せ・インバウンドSAL）を、新しい順に返す。同じ活動IDの行は最新だけ
function listOwnTriggerActivities_(userContext, days) {
  const sheet = ensureActivityDataSheet_(getSS_());
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const firstRow = findFirstActivityRowBySubmittedAt_(sheet, new Date(Date.now() - (days + 30) * 86400000));
  if (firstRow > lastRow) return [];
  const rows = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, AC.sfId + 1).getValues();
  const timezone = Session.getScriptTimeZone();
  const oldest = Date.now() - days * 86400000;
  const latestByActivity = {};
  rows.forEach(function(row) {
    const accountId = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
    if (accountId !== userContext.accountId) return;
    const activityId = String(row[AC.activityId] || "");
    if (activityId) latestByActivity[activityId] = row;
  });
  const items = [];
  Object.keys(latestByActivity).forEach(function(activityId) {
    const row = latestByActivity[activityId];
    const type = String(row[AC.type] || "");
    const kind = triggerKindOf_(type, row[AC.title]);
    // 対象：勉強会・打合せ・インバウンドSAL、および「AE同席」（アプリでは帯同の予定として報告されるが、発生源にできる）
    const isCandidateType = ["今週の勉強会", "今週の打合せ", "インバウンドSAL"].indexOf(type) >= 0 || (type === "今週の帯同" && kind === "AE同席");
    if (!isCandidateType) return;
    if (TRIGGER_EXCLUDED_KINDS.indexOf(kind) >= 0) return;
    const date = toValidDate_(row[AC.date]);
    if (!date || date.getTime() < oldest) return;
    const title = activityTitleOf_(row[AC.title]);
    if (!title) return;
    items.push({
      activityId: activityId,
      dateKey: Utilities.formatDate(date, timezone, "yyyy-MM-dd"),
      kind: kind,
      title: title,
      sfName: String(row[AC.sfName] || "").trim(),
      sfId: String(row[AC.sfId] || "").trim()
    });
  });
  items.sort(function(a, b) { return a.dateKey < b.dateKey ? 1 : a.dateKey > b.dateKey ? -1 : 0; });
  return items;
}

// 入力ページを開いたあとに1回取得する。画面側が「前週〜帯同の日」に絞って、種類（タグ）ごとに表示する
function getTriggerCandidates() {
  const userContext = getCurrentUserContext_();
  const cache = CacheService.getUserCache();
  const cached = cache.get(triggerCacheKey_(userContext));
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* 読み直す */ }
  }
  const result = { items: listOwnTriggerActivities_(userContext, TRIGGER_FETCH_DAYS) };
  cache.put(triggerCacheKey_(userContext), JSON.stringify(result), 300);
  return result;
}

// 前週より前の予定を、予定名（の一部）で探す。自分の報告だけが対象
function searchTriggerActivities(query) {
  const needle = normalizeSfLocationText_(String(query || ""));
  if (needle.length < 2) return { results: [] };
  const items = listOwnTriggerActivities_(getCurrentUserContext_(), TRIGGER_SEARCH_DAYS);
  const results = items.filter(function(item) {
    return normalizeSfLocationText_(item.title).indexOf(needle) >= 0 || normalizeSfLocationText_(item.sfName).indexOf(needle) >= 0;
  }).slice(0, TRIGGER_SEARCH_LIMIT);
  return { results: results };
}

// ==========================================================================
// 活動の種別判定（予定名の【タグ】から「帯同」「勉強会」「打合せ」…を決める。入力画面の候補と分析シートの両方で使う）
// ==========================================================================
// 予定名の最初の【タグ】から活動種別を決める
function activityKindOf_(type, title) {
  if (type === "インバウンドSAL") return "インバウンドSAL";
  if (type === "今週の勉強会") return "勉強会";
  const m = String(title || "").match(/【([^】]+)】/);
  const tag = m ? m[1] : "";
  if (/帯同|同行/.test(tag)) return "帯同";
  if (/AE同席|AE商談/.test(tag)) return "AE同席";
  if (/架電/.test(tag)) return "架電";
  if (/展示会/.test(tag)) return "展示会";
  if (/セミナー/.test(tag)) return "セミナー";
  if (/会食/.test(tag)) return "会食";
  if (/勉強会/.test(tag)) return "勉強会";
  if (/打合|打ち合|打ちあ/.test(tag)) return "打合せ";
  if (/sync/i.test(tag)) return "Sync";
  if (/個社検/.test(tag)) return "個社検";
  if (type === "今週の帯同") return "帯同";
  if (type === "今週の打合せ") return tag || "打合せ";
  return tag || "その他";
}

// ==========================================================================
// ■SECTION 10. SAL進捗・停滞アラート
//   SALの案件一覧（getSalCases_）、マイ週報からの状態・終了理由の更新（updateSalProgress）、
//   入力ページに出す「7日間以上停滞中」の件数（getSalAttention）、SAL着地見込みシートへの保存です。
// ==========================================================================

// 「SAL修正」バッジの件数。全行を読むので重く、画面を開くたびに走らせないよう短時間キャッシュする
// （保存・SAL更新のたびに clearMyReportHistoryCache_ で消える）。
function pendingSalCacheKey_(userContext) {
  return "salPending:v5:" + userContext.accountId;   // 2026-11-20：停滞を7日にしたので v5   // 2026-11-13：待機中・追客日を足したので v4
}

function getSalAttention() {
  const userContext = getCurrentUserContext_();
  const empty = { pending: 0, stale: 0, staleItems: [] };
  if (!userContext.email) return empty;
  const cache = CacheService.getUserCache();
  const cached = cache.get(pendingSalCacheKey_(userContext));
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* 読み直す */ }
  }
  const sheet = ensureActivityDataSheet_(getSS_());
  const pendingCases = getPendingSalCases_(sheet, userContext);
  // 2026-11-13：停滞の判定は salState（追客予定日を考える）。待機中・追客日の案件は停滞に数えない
  const stale = pendingCases
    .filter(function(item) { return item.salState === "stale"; })
    .sort(function(a, b) { return b.staleDays - a.staleDays; });
  const waiting = pendingCases.filter(function(item) { return item.salState === "waiting"; })
    .sort(function(a, b) { return a.salResumeDate < b.salResumeDate ? -1 : 1; });
  const due = pendingCases.filter(function(item) { return item.salState === "due"; });
  const brief = function(item) {
    return { dateText: item.dateText, scheduleName: item.scheduleName, staleDays: item.staleDays,
      salResumeDate: item.salResumeDate, salWaitMemo: item.salWaitMemo, resumeOverdue: Boolean(item.salResumeDate) };
  };
  const result = {
    pending: pendingCases.length,
    stale: stale.length,
    // 2026-10-28：停滞案件は全件渡す（以前は3件まで。4件以上あってもGeminiには3件に見えていた）。画面の表示は js_input 側で3件に絞る
    staleItems: stale.map(brief),
    waiting: waiting.length,
    waitingItems: waiting.map(brief),   // 先方都合で待機中（Geminiには「指摘不要」の枠で渡す）
    due: due.length,
    dueItems: due.map(brief)            // 今日が追客予定日（〜2日後まで）
  };
  cache.put(pendingSalCacheKey_(userContext), JSON.stringify(result), 600);
  return result;
}

// 2026-11-12：「来週の打ち手」の前に挟む ②SALの更新 で使う。日程調整中の案件を全部返す（7日未満も含む。停滞の長い順）
function getSalReviewCases() {
  const userContext = getCurrentUserContext_();
  if (!userContext.email) return { items: [], teamKey: "" };
  const sheet = ensureActivityDataSheet_(getSS_());
  const items = getPendingSalCases_(sheet, userContext)
    .slice()
    .sort(function(a, b) {
      // 停滞 → 追客日 → ふつうの調整中 → 待機中（待機中は下にまとめる）
      const order = { stale: 0, due: 1, "": 2, waiting: 3 };
      return (order[a.salState] - order[b.salState]) || ((Number(b.staleDays) || 0) - (Number(a.staleDays) || 0));
    });
  return { items: items, teamKey: userContext.teamKey || "" };
}

// 旧画面との互換用（件数だけ返す）
function getPendingSalCount() {
  return getSalAttention().pending;
}

const SAL_STALE_DAYS = 7;          // 2026-11-20：3日 → 7日（最後の更新からこの日数で停滞）
const SAL_RESUME_GRACE_DAYS = 3;   // 追客予定日から この日数過ぎたら停滞（2026-11-20 に停滞を7日にしたときも、こちらは3日のまま）

// ---------- 2026-11-13：先方都合で待つSAL（追客予定日） ----------
// 日程調整中のまま「追客予定日」を持てる。判定（salStateOf_）：
//   予定日なし …… 最後の更新から SAL_STALE_DAYS 日で「stale（停滞）」
//   予定日あり …… 予定日の前日まで「waiting（待機中）」／予定日〜2日後「due（追客日）」／予定日から3日過ぎたら「stale（停滞）」
const SAL_RESUME_MAX_DAYS = 183;   // 追客予定日は半年先まで

// 画面から来た日付（yyyy-MM-dd）を、日付（0時）にそろえる。おかしな値は空
function salResumeDateOf_(value) {
  const text = String(value || "").trim();
  const m = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return "";
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return isNaN(d.getTime()) ? "" : d;
}

function salTodayStart_() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate());
}

// 入力チェック（保存の前）：予定日は今日〜半年先、メモは必須
function assertSalResumeInput_(status, resumeDate, memo, allowPast) {
  if (!String(resumeDate || "").trim()) return;
  if (status !== SAL_STATUS_PENDING) return;   // 調整中以外では使わない（保存もしない）
  const d = salResumeDateOf_(resumeDate);
  if (!d) throw new Error("追客予定日の日付を確認してください。");
  const today = salTodayStart_();
  if (!allowPast && d.getTime() < today.getTime()) throw new Error("追客予定日は今日以降の日付にしてください。");
  if (d.getTime() > today.getTime() + SAL_RESUME_MAX_DAYS * 86400000) throw new Error("追客予定日は半年先までにしてください（それより先なら、いったん「終了」にしてください）。");
  if (!String(memo || "").trim()) throw new Error("追客予定日を入れたときは、待機メモ（先方の事情など）を入力してください。");
}

function assertSalResumeFilled_(details) {
  (details || []).forEach(function(item) {
    if (!item) return;
    // 日ごとの保存では、前に入れた予定日が過ぎていても保存し直せるようにする（今日以降のチェックは画面で、入力し直したときだけ）
    assertSalResumeInput_(String(item.salStatus || "").trim(), item.salResumeDate, item.salWaitMemo, true);
  });
}

function salResumeDateKey_(row) {
  const d = toValidDate_(row[AC.salResumeDate]);
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone() || "Asia/Tokyo", "yyyy-MM-dd") : "";
}

// 案件の状態：waiting（待機中）／due（追客日）／stale（停滞）／""（ふつうの調整中）
function salStateOf_(row, status) {
  if (status !== SAL_STATUS_PENDING) return "";
  const resume = toValidDate_(row[AC.salResumeDate]);
  if (resume) {
    const start = new Date(resume.getFullYear(), resume.getMonth(), resume.getDate()).getTime();
    const today = salTodayStart_().getTime();
    if (today < start) return "waiting";
    return today - start >= SAL_RESUME_GRACE_DAYS * 86400000 ? "stale" : "due";
  }
  return salStaleDays_(row) >= SAL_STALE_DAYS ? "stale" : "";
}

// 停滞の日数（表示用）：予定日ありは「予定日から何日過ぎたか」、なしは今まで通り「最後の更新から何日か」
function salOverdueDays_(row, state) {
  const resume = toValidDate_(row[AC.salResumeDate]);
  if (resume && state === "stale") {
    const start = new Date(resume.getFullYear(), resume.getMonth(), resume.getDate()).getTime();
    return Math.max(0, Math.floor((salTodayStart_().getTime() - start) / 86400000));
  }
  return salStaleDays_(row);
}

function salStaleDays_(row) {
  const updated = toValidDate_(row[AC.salUpdatedAt]);
  const answered = toValidDate_(row[AC.answeredAt]);
  const latest = Math.max(updated ? updated.getTime() : 0, answered ? answered.getTime() : 0);
  return latest ? Math.max(0, Math.floor((Date.now() - latest) / 86400000)) : 0;
}

// 2026-10-27：SAL案件は直近1年に回答した行だけを読む（シート全体を毎回読むと、データが増えるほど画面が遅くなるため）
const SAL_CASE_LOOKBACK_DAYS = 365;

// SAL案件の一覧（5分キャッシュ）。保存・SAL進捗の更新をすると clearMyReportHistoryCache_ で消える
function salCasesCacheKey_(userContext) {
  return "salCases:v5:" + userContext.accountId;   // 2026-11-20：停滞を7日にしたので v5   // 2026-11-17：dateKey を足したので v4   // 2026-11-17：インバウンドSALキャンセルを足したので v3   // 2026-11-13：追客予定日を足したので v2
}

function getSalCasesCached_(sheet, userContext) {
  const cache = CacheService.getUserCache();
  const cached = cache.get(salCasesCacheKey_(userContext));
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* 読み直す */ }
  }
  const cases = getSalCases_(sheet, userContext);
  const serialized = JSON.stringify(cases);
  if (serialized.length < 90000) cache.put(salCasesCacheKey_(userContext), serialized, 300);
  return cases;
}

function getSalCases_(sheet, userContext) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const firstRow = findFirstActivityRowBySubmittedAt_(sheet, new Date(Date.now() - SAL_CASE_LOOKBACK_DAYS * 86400000));
  if (firstRow > lastRow) return [];
  // 使う列（〜SAL不成立理由詳細）だけを読む
  // 2026-11-13：SALランク（みずほ）・追客予定日・待機メモも読む（以前は SALランクの列まで読んでおらず、マイ週報のランク表示が空になっていた）
  const width = Math.max(AC.responseId, AC.answeredAt, AC.type, AC.date, AC.title, AC.salFlag, AC.email,
    AC.salStatus, AC.salUpdatedAt, AC.activityId, AC.lostReason, AC.lostReasonDetail,
    AC.salRank, AC.salRankAReason, AC.salResumeDate, AC.salWaitMemo) + 1;
  const rows = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, width).getValues();
  const latestBySchedule = {};
  rows.forEach((row, index) => {
    const storedAccountId = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
    if (!storedAccountId || storedAccountId !== userContext.accountId) return;
    // ★帯同・打合せ（展示会・架電）・インバウンドSALを対象にする
    const activityType = String(row[AC.type] || "");
    if (activityType !== "今週の帯同" && activityType !== "今週の打合せ" && activityType !== "インバウンドSAL") return;
    if (isExcludedScheduleTitle_(row[AC.title])) return;   // 2026-10-13：AE同席・AE商談・SyncはSAL案件・停滞アラートに出さない
    const activityId = String(row[AC.activityId] || "").trim();
    if (!activityId) return;
    const dateKey = formatHistoryDate_(row[AC.date], "yyyy-MM-dd");
    const scheduleKey = normalizeScheduleDedupKey_(row[AC.title]);
    if (!dateKey || !scheduleKey) return;
    const submittedAt = toValidDate_(row[AC.answeredAt]);
    const statusUpdatedAt = toValidDate_(row[AC.salUpdatedAt]);
    const latestAt = Math.max(submittedAt ? submittedAt.getTime() : 0, statusUpdatedAt ? statusUpdatedAt.getTime() : 0);
    const dedupKey = activityId || (storedAccountId + "|" + dateKey + "|" + scheduleKey);
    const existing = latestBySchedule[dedupKey];
    if (!existing || latestAt > existing.latestAt || (latestAt === existing.latestAt && index > existing.index)) {
      latestBySchedule[dedupKey] = {row:row, index:index, latestAt:latestAt};
    }
  });
  return Object.keys(latestBySchedule).map(key => latestBySchedule[key].row).filter(row => {
    const status = normalizeSalStatus_(row[AC.salStatus], row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true");
    return SAL_STATUSES.indexOf(status) >= 0;
  }).map(row => {
    const status = normalizeSalStatus_(row[AC.salStatus], row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true");
    return {
      activityId:String(row[AC.activityId] || ""),
      responseId:String(row[AC.responseId] || ""),
      submittedAtText:formatHistoryDate_(row[AC.answeredAt], "M月d日 HH:mm"),
      updatedAtText:formatHistoryDate_(row[AC.salUpdatedAt], "M月d日 HH:mm"),
      dateText:formatHistoryDate_(row[AC.date], "M/d"),
      dateKey:formatHistoryDate_(row[AC.date], "yyyy-MM-dd"),   // 2026-11-17：インバウンドSALを今Qの分だけ出すのに使う
      scheduleName:cleanScheduleName_(row[AC.title]),
      status:status,
      salLostReason: String(row[AC.lostReason] || ""), // ★終了理由を取得
      salLostReasonDetail: String(row[AC.lostReasonDetail] || ""), // ★終了理由詳細を取得
      salRank: String(row[AC.salRank] || ""),                 // みずほ：SALランク
      salRankAReason: String(row[AC.salRankAReason] || ""),   // みずほ：ランクAの理由
      staleDays: salOverdueDays_(row, salStateOf_(row, status)),
      salState: salStateOf_(row, status),                     // 2026-11-13：waiting／due／stale／""
      salResumeDate: status === SAL_STATUS_PENDING ? salResumeDateKey_(row) : "",
      salWaitMemo: status === SAL_STATUS_PENDING ? String(row[AC.salWaitMemo] || "") : ""
    };
  }).sort((a, b) => {
    const pendingDiff = Number(b.status === SAL_STATUS_PENDING) - Number(a.status === SAL_STATUS_PENDING);
    return pendingDiff || (String(b.dateText) + String(b.scheduleName)).localeCompare(String(a.dateText) + String(a.scheduleName));
  });
}

function getPendingSalCases_(sheet, userContext) {
  return getSalCasesCached_(sheet, userContext).filter(item => item.status === SAL_STATUS_PENDING);
}

function deduplicateHistoryItems_(items) {
  const source = items || [];
  const seen = {};
  const result = [];
  for (let index = source.length - 1; index >= 0; index--) {
    const item = source[index];
    const type = String(item.type || "");
    if (["今週の帯同", "今週の勉強会", "今週の打合せ"].indexOf(type) < 0) {
      result.unshift(item);
      continue;
    }
    const rawScheduleName = String(item.scheduleName || "");
    const legacyActivityKey = hasInvalidScheduleTime_(rawScheduleName) && item.activityId ? "|" + String(item.activityId) : "";
    const key = [type, String(item.dateText || ""), rawScheduleName.replace(/[　\s]+/g, " ").trim().toLowerCase() + legacyActivityKey].join("|");
    if (seen[key]) continue;
    seen[key] = true;
    result.unshift(item);
  }
  return result;
}

// ---- SAL更新履歴：入力ページの保存でもSALの「初回登録」「変更」を記録する ----
// マイ週報での更新(updateSalProgress)に加え、入力ページで状態を決めた／直したときも1行ずつ残す。
// これで「ある時点で何件が調整中／調整済み／終了だったか」を、履歴から再現できる（server_analytics.gs の分析_SAL状態履歴）。
function readSalStatesForDate_(sheet, responseId, dateKey) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  const firstRow = findFirstActivityRowBySubmittedAt_(sheet, new Date(Date.now() - 90 * 86400000));
  if (firstRow > lastRow) return {};
  const rows = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, AC.lostReasonDetail + 1).getValues();
  const states = {};
  rows.forEach(function(row) {
    if (String(row[AC.responseId] || "").trim() !== responseId) return;
    if (weeklyEntryDateKey_(row[AC.date]) !== dateKey) return;
    const activityId = String(row[AC.activityId] || "");
    if (!activityId) return;
    states[activityId] = {
      status: normalizeSalStatus_(row[AC.salStatus], row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true"),
      reason: String(row[AC.lostReason] || ""),
      detail: String(row[AC.lostReasonDetail] || "")
    };
  });
  return states;
}

function logSalStatusEventsFromSave_(ss, userContext, now, before, savedRows) {
  const events = [];
  savedRows.forEach(function(row) {
    const status = String(row[AC.salStatus] || "");
    if (!status) return;
    const activityId = String(row[AC.activityId] || "");
    const previous = before[activityId];
    const reason = String(row[AC.lostReason] || "");
    const detail = String(row[AC.lostReasonDetail] || "");
    let source = "";
    if (!previous) source = "初回登録";
    else if (previous.status !== status || previous.reason !== reason || previous.detail !== detail) source = "入力ページ";
    if (!source) return;
    events.push([
      now, userContext.email || "", userContext.name || "", activityId, row[AC.responseId] || "",
      row[AC.date] || "", cleanScheduleName_(row[AC.title]), previous ? previous.status : "", status,
      reason, detail, source
    ]);
  });
  if (!events.length) return;
  const sheet = ensureSalStatusHistorySheet_(ss);
  sheet.getRange(sheet.getLastRow() + 1, 1, events.length, SAL_STATUS_HISTORY_HEADERS.length).setValues(events);
}

// salRank・salRankAReason（2026-11-11）：みずほチームが「日程調整済み」にするときのSALランク（A/B/C）とAの理由。ほかのチームは使わない
function updateSalProgress(activityId, nextStatus, lostReason, lostReasonDetail, salRank, salRankAReason, salResumeDate, salWaitMemo) {
  const id = String(activityId || "").trim();
  const status = String(nextStatus || "").trim();
  if (!id) throw new Error("更新対象の案件を確認できませんでした。");
  if (SAL_STATUSES.indexOf(status) < 0) throw new Error("SAL進捗ステータスを確認してください。");

  // 終了系ステータスのときだけ終了理由を保存する。調整中・調整済みに戻した場合は理由を消す。
  const isClosed = SAL_STATUSES_CLOSED.indexOf(status) >= 0 || status === SAL_STATUS_NO_ANSWER;
  const reason = isClosed ? String(lostReason || "").trim() : "";
  const reasonDetail = isClosed && reason.indexOf("その他") >= 0 ? String(lostReasonDetail || "").trim() : "";
  if (isClosed && !reason) throw new Error("終了理由を選択してください。");
  if (isClosed && reason.indexOf("その他") >= 0 && !reasonDetail) throw new Error("その他の詳細理由を入力してください。");

  const lock = LockService.getScriptLock();
  const userContext = getCurrentUserContext_();
  try {
    lock.waitLock(30000);
    const ss = getSS_();
    const sheet = ensureActivityDataSheet_(ss);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error("更新対象の案件を確認できませんでした。");

    const activityIds = sheet.getRange(2, acCol_("activityId"), lastRow - 1, 1).getDisplayValues();
    let rowNumber = 0;
    for (let i = activityIds.length - 1; i >= 0; i--) {
      if (String(activityIds[i][0] || "").trim() === id) { rowNumber = i + 2; break; }
    }
    if (!rowNumber) throw new Error("更新対象の案件を確認できませんでした。");

    const row = sheet.getRange(rowNumber, 1, 1, ACTIVITY_DATA_HEADERS.length).getValues()[0];
    const storedEmail = String(row[AC.email] || "").trim().toLowerCase();
    const storedAccountId = storedEmail.split("@")[0];
    const activityType = String(row[AC.type] || "");
    const currentStatus = normalizeSalStatus_(row[AC.salStatus], row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true");

    if (storedAccountId !== userContext.accountId || (activityType !== "今週の帯同" && activityType !== "今週の打合せ" && activityType !== "インバウンドSAL")) {
      throw new Error("この案件を更新する権限がありません。");
    }
    // みずほ：日程調整済みのときはSALランクが必須（Aなら理由も）。それ以外の状態にしたらランクは消す
    // 2026-11-17：インバウンドSALは、入力したときのランクをそのまま使う（キャンセル→戻すでランクを聞き直さない・消さない）
    const mzRankTarget = isMizuhoTeam_(userContext.teamKey) && activityType !== "インバウンドSAL";
    const rank = mzRankTarget && status === SAL_STATUS_CONFIRMED ? mzPick_(salRank, MIZUHO_OPTIONS.salRank) : "";
    const rankReason = rank === "A" ? mzText_(salRankAReason, 1000) : "";
    if (mzRankTarget && status === SAL_STATUS_CONFIRMED && !rank) throw new Error("SALランク（A／B／C）を選んでください。");
    if (rank === "A" && !rankReason) throw new Error("ランクAの理由を入力してください。");
    const rankChanged = mzRankTarget && (String(row[AC.salRank] || "") !== rank || String(row[AC.salRankAReason] || "") !== rankReason);
    // 2026-11-13：追客予定日・待機メモ（日程調整中のときだけ。それ以外にしたら消す）
    assertSalResumeInput_(status, salResumeDate, salWaitMemo, String(salResumeDate || "").trim() === salResumeDateKey_(row));   // 前と同じ予定日なら、過ぎていてもよい
    const resume = status === SAL_STATUS_PENDING ? salResumeDateOf_(salResumeDate) : "";
    const resumeKey = resume ? Utilities.formatDate(resume, Session.getScriptTimeZone() || "Asia/Tokyo", "yyyy-MM-dd") : "";
    const waitMemo = resume ? mzText_(salWaitMemo, 500) : "";
    const resumeChanged = salResumeDateKey_(row) !== resumeKey || String(row[AC.salWaitMemo] || "") !== waitMemo;
    const onlyResumeChanged = currentStatus === status && String(row[AC.lostReason] || "") === reason && String(row[AC.lostReasonDetail] || "") === reasonDetail && !rankChanged;
    if (currentStatus === status && String(row[AC.lostReason] || "") === reason && String(row[AC.lostReasonDetail] || "") === reasonDetail && !rankChanged && !resumeChanged) {
      return getMyReportHistory(true);
    }

    const now = new Date();
    // 1回の書き込みにまとめる（セルごとに setValue するより速く、途中で失敗して中途半端になることもない）
    row[AC.version] = ACTIVITY_DATA_SCHEMA_VERSION;
    row[AC.salFlag] = isSalCountedStatus_(status);
    row[AC.salStatus] = status;
    row[AC.salUpdatedAt] = now;
    row[AC.salUpdatedBy] = userContext.email || "";
    row[AC.lostReason] = reason;
    row[AC.lostReasonDetail] = reasonDetail;
    row[AC.createdSal] = isSalCountedStatus_(status) ? 1 : "";
    row[AC.updatedAt] = now;
    row[AC.salResumeDate] = resume;
    row[AC.salWaitMemo] = waitMemo;
    if (mzRankTarget) {
      row[AC.salRank] = rank;
      row[AC.salRankAReason] = rankReason;
      if (!isSalCountedStatus_(status)) row[AC.mpbFreeeSal] = "";   // MPB×freee連携SALはSALのときだけ
    }
    sheet.getRange(rowNumber, 1, 1, ACTIVITY_DATA_HEADERS.length).setValues([row]);
    try {
      syncMizuhoSheet_([row], userContext, null);   // みずほ専用シートのSAL結果も合わせる
    } catch (mizuhoError) { console.error("みずほ専用シートへの書き込みに失敗：" + mizuhoError); }

    // 追客予定日・待機メモだけを変えたときは履歴に残さない（分析の「状態変更回数」が増えないように）。それ以外は今まで通り残す
    if (!onlyResumeChanged) {
      ensureSalStatusHistorySheet_(ss).appendRow([
        now, userContext.email || "", userContext.name || "", id, row[AC.responseId] || "",
        row[AC.date] || "", cleanScheduleName_(row[AC.title]), currentStatus, status,
        reason, reasonDetail, "マイ週報"
      ]);
    }
    clearMyReportHistoryCache_(userContext, now);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
  return getMyReportHistory(true);
}

const SAL_SIM_SHEET = "SAL着地見込み";

// ヘッダーを新仕様に変更
const SAL_SIM_HEADERS = ["メール", "氏名", "所属チーム", "対象週", "目標SAL数", "現状SAL実績", "転換率", "必要帯同数", "更新日時"];

function ensureSalSimSheet_(ss) {
  let sheet = ss.getSheetByName(SAL_SIM_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(SAL_SIM_SHEET);
    sheet.getRange(1, 1, 1, SAL_SIM_HEADERS.length).setValues([SAL_SIM_HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function saveSalSimulatorConfig(target, current, currentRate, weekKey) {
  const userContext = getCurrentUserContext_();
  const ss = getSS_();
  const sheet = ensureSalSimSheet_(ss);


  const targetNum = Number(target) || 0;
  const currentNum = Number(current) || 0;
  const rateNum = Number(currentRate) || 0;
  const shortage = Math.max(0, targetNum - currentNum);
  const requiredTaido = rateNum > 0 ? Math.ceil(shortage / (rateNum / 100)) : "";


  const row = [
    userContext.email,
    userContext.name,
    userContext.channelName || userContext.teamKey,
    String(weekKey || ""),
    targetNum,
    currentNum,
    rateNum,
    requiredTaido,
    new Date()
  ];


  // 同じ人・同じ週の行があれば上書き、なければ追加
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
    for (let i = 0; i < values.length; i++) {
      // 対象週はスプレッドシートが日付に自動変換するため、文字列ではなく日付キーで比較する
      // （以前は一致せず、保存のたびに行が増えていた）。メールはドメイン違いを吸収するためアカウントIDで比較する。
      if (String(values[i][0]).toLowerCase().split("@")[0] === userContext.accountId &&
          weeklyEntryDateKey_(values[i][3]) === String(weekKey || "")) {
        sheet.getRange(i + 2, 1, 1, row.length).setValues([row]);
        return true;
      }
    }
  }
  sheet.appendRow(row);
  return true;
}

// ==========================================================================
// ■SECTION 11. マイ週報のデータ
//   マイ週報ページの全データ（getMyReportHistory）を作ります。Q（四半期）の期間、週ごとの件数、カレンダーのタグ集計、
//   SAL、アクションプランをまとめて返します。結果は短時間キャッシュします（保存のたびに消えます）。
// ==========================================================================

// チームの予定キャッシュ（キャッシュ_チーム名）を読む。1回の呼び出しの中では1度だけ読む
// 2026-10-27：マイ週報を開くと、同じシートを全行2回読んでいたため
const TEAM_CACHE_ROWS_MEMO_ = {};
function readTeamCacheRows_(teamKey) {
  if (TEAM_CACHE_ROWS_MEMO_[teamKey]) return TEAM_CACHE_ROWS_MEMO_[teamKey];
  const sheet = getSS_().getSheetByName("キャッシュ_" + teamKey);
  const rows = sheet && sheet.getLastRow() >= 2 ? sheet.getDataRange().getValues() : [];
  TEAM_CACHE_ROWS_MEMO_[teamKey] = rows;
  return rows;
}

function getCalendarActivitySummaries_(userContext, weekKeys) {
  const summaries = {};
  (weekKeys || []).forEach(key => summaries[key] = { details: [], otherTags: [] });
  if (!userContext.teamKey || !Object.keys(summaries).length) return summaries;
  const rows = readTeamCacheRows_(userContext.teamKey);
  if (rows.length < 2) return summaries;
  const otherCountsByWeek = {};
  Object.keys(summaries).forEach(key => otherCountsByWeek[key] = {});
  for (let i = 1; i < rows.length; i++) {
    const accountId = String(rows[i][1] || "").toLowerCase().split("@")[0];
    if (accountId !== userContext.accountId) continue;
    const rowDate = toValidDate_(rows[i][0]);
    if (!rowDate) continue;
    const weekKey = formatHistoryDate_(getWeekStart_(rowDate), "yyyy-MM-dd");
    if (!summaries[weekKey]) continue;
    let events = [];
    try { events = JSON.parse(rows[i][2] || "[]"); } catch (error) { events = []; }
    events.forEach(event => {
      const title = String(event.title || "").trim();
      if (!title) return;
      const detailedType = classifyDetailedActivity_(title);
      if (detailedType) {
        const timeText = formatCachedEventTime_(event.start).replace(/^\[|\]$/g, "");
        summaries[weekKey].details.push({
          type: detailedType,
          dateText: formatHistoryDate_(rowDate, "M/d"),
          timeText: timeText,
          scheduleName: title
        });
      }
      extractScheduleTags_(title).forEach(tag => {
        if (isDetailedActivityTag_(tag)) return;
        otherCountsByWeek[weekKey][tag] = (otherCountsByWeek[weekKey][tag] || 0) + 1;
      });
    });
  }
  Object.keys(summaries).forEach(key => {
    summaries[key].details.sort((a, b) => (a.dateText + a.timeText).localeCompare(b.dateText + b.timeText));
    summaries[key].otherTags = Object.keys(otherCountsByWeek[key]).sort().map(tag => ({ tag: tag, count: otherCountsByWeek[key][tag] }));
  });
  return summaries;
}

function classifyDetailedActivity_(title) {
  if (isExcludedScheduleTitle_(title)) return "";
  if (KEYWORDS_TAIDO.some(keyword => title.indexOf(keyword) >= 0)) return "帯同";
  if (KEYWORDS_STUDY.some(keyword => title.indexOf(keyword) >= 0)) return "勉強会";
  if (KEYWORDS_MTG.some(keyword => title.indexOf(keyword) >= 0)) return "打合せ";
  return "";
}

function extractScheduleTags_(title) {
  const tags = [];
  const regex = /【([^】]+)】/g;
  let match;
  while ((match = regex.exec(String(title || ""))) !== null) tags.push(match[1].trim());
  return tags;
}

function isDetailedActivityTag_(tag) {
  return /^(帯同|同行|AE同席|AE商談|勉強会|展示会|セミナー|移動|会食|個社検|Sync|sync|SYNC|打合せ|打ち合わせ|打ちあわせ|打合)/.test(String(tag || ""));
}

function getQuarterActivityTagCounts_(userContext, period, now) {
  const counts = {
    sync: 0,
    companyReview: 0,
    aeAttendance: 0,
    travel: 0,
    meal: 0,
    exhibitionSeminar: 0,
    meeting: 0
  };
  if (!userContext.teamKey) return counts;
  const rows = readTeamCacheRows_(userContext.teamKey);
  if (rows.length < 2) return counts;
  const rangeStart = period.quarterStart.getTime();
  const rangeEnd = Math.min((now || new Date()).getTime(), period.quarterEnd.getTime());
  for (let rowIndex = 1; rowIndex < rows.length; rowIndex++) {
    const accountId = String(rows[rowIndex][1] || "").toLowerCase().split("@")[0];
    if (accountId !== userContext.accountId) continue;
    const rowDate = toValidDate_(rows[rowIndex][0]);
    if (!rowDate || rowDate.getTime() < rangeStart || rowDate.getTime() > rangeEnd) continue;
    let events = [];
    try { events = JSON.parse(rows[rowIndex][2] || "[]"); } catch (error) { events = []; }
    events.forEach(event => {
      const categories = {};
      extractScheduleTags_(String(event.title || "")).forEach(tag => {
        const compact = String(tag || "").replace(/\s+/g, "");
        if (compact.indexOf("個社検") === 0) categories.companyReview = true;
        if (compact.indexOf("移動") === 0) categories.travel = true;
        if (compact.indexOf("会食") === 0) categories.meal = true;
        if (compact.indexOf("展示会") === 0 || compact.indexOf("セミナー") === 0) categories.exhibitionSeminar = true;
        if (/^(打合せ|打ち合わせ|打合わせ)/.test(compact)) categories.meeting = true;
      });
      Object.keys(categories).forEach(key => counts[key]++);
    });
  }
  return counts;
}

/**
 * ログイン中の本人に紐づく週報だけを返す。
 * 同じ週に複数回送信した場合は、最新の送信内容を表示する。
 */
// 2026-11-17：自分の行を週ごとにまとめる（getMyReportHistory と getPreviousQuarterSummary で共通）
function collectMyWeekReports_(sheet, userContext, readStartDate, now) {
  const firstRow = findFirstActivityRowBySubmittedAt_(sheet, readStartDate);
  const lastRow = sheet.getLastRow();
  const rows = firstRow <= lastRow
    ? sheet.getRange(firstRow, 1, lastRow - firstRow + 1, ACTIVITY_DATA_HEADERS.length).getValues()
    : [];
  const nameCounts = getMemberNameCounts_();
  const canUseLegacyName = nameCounts[userContext.name] === 1;
  const responses = {};
  let ambiguousLegacyRows = 0;
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const storedEmail = String(row[AC.email] || "").trim().toLowerCase();
    const storedAccountId = storedEmail.split('@')[0];
    const storedName = String(row[AC.name] || "");
    const isOwnedByEmail = storedAccountId && storedAccountId === userContext.accountId;
    const isOwnedLegacy = !storedEmail && canUseLegacyName && storedName === userContext.name;
    if (!storedEmail && !canUseLegacyName && storedName === userContext.name) ambiguousLegacyRows++;
    if (!isOwnedByEmail && !isOwnedLegacy) continue;
    const responseId = String(row[AC.responseId] || ("legacy-" + (firstRow + i)));
    const rowSubmittedAt = toValidDate_(row[AC.answeredAt]);
    if (!responses[responseId]) {
      const weekStart = toValidDate_(row[AC.weekStart]) || getWeekStart_(rowSubmittedAt || now);
      responses[responseId] = {
        responseId: responseId,
        submittedAt: rowSubmittedAt || new Date(0),
        weekStart: weekStart,
        name: storedName || userContext.name,
        issues: "",
        weeklyReview: "",
        savedAtByDate: {},   // 日付 → その日を保存した時刻（同じ週の回答が2つに分かれたときに使う）
        items: []
      };
    }
    const response = responses[responseId];
    // 2026-10-27：「最新の回答」は、回答の中でいちばん新しい行の時刻で決める（以前は最初の行の時刻で、古い方を選ぶことがあった）
    if (rowSubmittedAt && rowSubmittedAt.getTime() > response.submittedAt.getTime()) response.submittedAt = rowSubmittedAt;
    const rowDateKey = weeklyEntryDateKey_(row[AC.date]);
    response.savedAtByDate[rowDateKey] = Math.max(response.savedAtByDate[rowDateKey] || 0, rowSubmittedAt ? rowSubmittedAt.getTime() : 0);
    if (!response.weeklyReview && row[AC.weeklyReview]) response.weeklyReview = String(row[AC.weeklyReview]);
    if (!response.issues && row[AC.issues]) response.issues = String(row[AC.issues]);
    const type = String(row[AC.type] || "");
    if (type && type !== "報告のみ" && !isExcludedScheduleTitle_(row[AC.title])) {
      response.items.push(historyItemFromRow_(row));
    }
  }
  // 2026-10-27：同じ週が複数の回答IDに分かれていても（PCとスマホ・2つのタブで別々に保存したなど）、全部を合わせて数える。
  // 以前は最新の回答だけを使っていたため、もう片方に保存した日の帯同・SALが集計から消えていた。
  const responsesByWeek = {};
  Object.keys(responses).forEach(key => {
    const response = responses[key];
    const weekKey = Utilities.formatDate(response.weekStart, Session.getScriptTimeZone(), "yyyy-MM-dd");
    (responsesByWeek[weekKey] = responsesByWeek[weekKey] || []).push(response);
  });
  const latestByWeek = {};
  Object.keys(responsesByWeek).forEach(weekKey => {
    latestByWeek[weekKey] = mergeWeekResponses_(responsesByWeek[weekKey]);
  });
  return { latestByWeek: latestByWeek, ambiguousLegacyRows: ambiguousLegacyRows };
}

// 2026-11-17：マイデータの「前Q」を押したときだけ読む（ふだんは読まないので、マイデータを開く速さは変わらない）
function getPreviousQuarterSummary() {
  const userContext = getCurrentUserContext_();
  if (!userContext.email) throw new Error("ログイン中のメールアドレスを確認できませんでした。");
  const now = new Date();
  const period = buildHistoryPeriod_(now);
  const prevQuarterStart = new Date(period.quarterStart.getFullYear(), period.quarterStart.getMonth() - 3, 1);
  const prevQuarterEnd = new Date(period.quarterStart.getTime() - 1);
  const cache = CacheService.getUserCache();
  const cacheKey = "myPrevQuarter:v1:" + userContext.accountId + ":" + period.quarterStartKey;
  const cached = cache.get(cacheKey);
  if (cached) { try { return JSON.parse(cached); } catch (e) { /* 読み直す */ } }
  const sheet = ensureActivityDataSheet_(getSS_());
  const collected = collectMyWeekReports_(sheet, userContext, new Date(prevQuarterStart.getTime() - 7 * 86400000), now);
  const startKey = formatHistoryDate_(prevQuarterStart, "yyyy-MM-dd");
  const endKey = formatHistoryDate_(prevQuarterEnd, "yyyy-MM-dd");
  const summary = summarizeHistoryReports_(Object.keys(collected.latestByWeek).map(function(key) {
    const report = buildHistoryReport_(collected.latestByWeek[key], key);
    return { counts: countHistoryItems_((report.items || []).filter(function(item) { return item.dateKey >= startKey && item.dateKey <= endKey; })) };
  }));
  try {
    summary.activityTags = getQuarterActivityTagCounts_(userContext, { quarterStart: prevQuarterStart, quarterEnd: prevQuarterEnd }, now);
  } catch (e) { summary.activityTags = {}; }
  const result = { label: formatHistoryDate_(prevQuarterStart, "yyyy年M月") + "〜" + formatHistoryDate_(prevQuarterEnd, "M月"), summary: summary };
  cache.put(cacheKey, JSON.stringify(result), 300);
  return result;
}

function getMyReportHistory(forceRefresh) {
  const userContext = getCurrentUserContext_();
  if (!userContext.email) throw new Error("ログイン中のメールアドレスを確認できませんでした。");
  const now = new Date();
  const period = buildHistoryPeriod_(now);
  const cache = CacheService.getUserCache();
  const cacheKey = getMyReportHistoryCacheKey_(userContext, period);
  const ss = getSS_();
  const sheet = ensureActivityDataSheet_(ss);
  const cached = forceRefresh ? null : cache.get(cacheKey);
  if (cached) {
    try {
      const result = JSON.parse(cached);
      result.salCases = getSalCasesCached_(sheet, userContext);
      result.pendingSalCases = result.salCases.filter(item => item.status === SAL_STATUS_PENDING);
      result.dailyCheckins = getDailyCheckinCalendar_(userContext, ss);
      result.actionPlan = getActionPlanForUser_(userContext, false);
      return result;
    } catch (e) {
      cache.remove(cacheKey);
    }
  }
  const readStartDate = new Date(Math.min(
    period.quarterStart.getTime() - 7 * 86400000,   // ← 7日前倒し
    period.previousMonthStart.getTime(),
    period.previousTwoWeeksStart.getTime()
  ));
  const collected = collectMyWeekReports_(sheet, userContext, readStartDate, now);   // 2026-11-17：週ごとにまとめる処理を共通にした
  const latestByWeek = collected.latestByWeek;
  const ambiguousLegacyRows = collected.ambiguousLegacyRows;
  const relevantStartKey = Utilities.formatDate(readStartDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
  const latestReports = Object.keys(latestByWeek)
    .map(key => buildHistoryReport_(latestByWeek[key], key))
    .filter(report => report.weekKey >= relevantStartKey)
    .sort((a, b) => b.weekKey.localeCompare(a.weekKey));
  const calendarByWeek = getCalendarActivitySummaries_(userContext, latestReports.map(report => report.weekKey));
  latestReports.forEach(report => {
    report.calendarActivities = calendarByWeek[report.weekKey] || { details: [], otherTags: [] };
  });
  const quarterReports = latestReports.map(report => ({
  counts: countHistoryItems_((report.items || []).filter(item =>
    item.dateKey >= period.quarterStartKey && item.dateKey <= period.quarterEndKey))
   }));
  const summary = summarizeHistoryReports_(quarterReports);
  summary.activityTags = getQuarterActivityTagCounts_(userContext, period, now);
  const comparison = {
    currentWeek: summarizeHistoryReports_(latestReports.filter(report => report.weekKey === period.currentWeekKey)),
    previousWeek: summarizeHistoryReports_(latestReports.filter(report => report.weekKey === period.previousWeekKey)),
    currentMonth: summarizeHistoryReports_(latestReports.filter(report => report.monthKey === period.currentMonthKey)),
    previousMonth: summarizeHistoryReports_(latestReports.filter(report => report.monthKey === period.previousMonthKey))
  };
  if (forceRefresh) CacheService.getUserCache().remove(salCasesCacheKey_(userContext));
  const salCases = getSalCasesCached_(sheet, userContext);   // 2026-10-27：以前は同じ全件読みを2回していた
  const result = {
    user: { name: userContext.name, email: userContext.email, teamKey: userContext.teamKey, channelName: userContext.channelName },
    summary: summary,
    comparison: comparison,
    period: serializeHistoryPeriod_(period),
    reports: latestReports,
    salCases: salCases,
    pendingSalCases: salCases.filter(item => item.status === SAL_STATUS_PENDING),
    dailyCheckins: getDailyCheckinCalendar_(userContext, ss),
    actionPlan: getActionPlanForUser_(userContext, Boolean(forceRefresh)),
    legacyNotice: ambiguousLegacyRows > 0
      ? "同姓同名の方がいるため、本人を特定できない過去データは表示していません。今後の回答は正しく蓄積されます。"
      : ""
  };
  const serialized = JSON.stringify(result);
  if (serialized.length < 90000) cache.put(cacheKey, serialized, 300);
  return result;
}

// 活動報告データの1行を、マイ週報・振り返り用の1件に変換する（getMyReportHistory と generateWeeklyReviewData で共通）
function historyItemFromRow_(row) {
  const salFlag = row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true";
  return {
    type: String(row[AC.type] || ""),
    dateKey: weeklyEntryDateKey_(row[AC.date]),
    dateText: formatHistoryDate_(row[AC.date], "M/d"),
    scheduleName: cleanScheduleName_(row[AC.title]),
    salFlag: salFlag,
    salStatus: normalizeSalStatus_(row[AC.salStatus], salFlag),
    salUpdatedAtText: formatHistoryDate_(row[AC.salUpdatedAt], "M月d日 HH:mm"),
    activityId: String(row[AC.activityId] || ""),
    dashinStatus: String(row[AC.dashin] || ""),
    agreementStatus: String(row[AC.agreement] || ""),
    meetingContent: String(row[AC.meetingContent] || ""),
    tools: String(row[AC.tools] || ""),
    plannedMeasure: String(row[AC.plannedMeasure] || ""),
    plannedDetail: String(row[AC.plannedDetail] || ""),
    participants: String(row[AC.participants] || ""),
    studyContent: String(row[AC.studyContent] || ""),
    nextAction: String(row[AC.nextAction] || ""),
    studyMaterialUrl: String(row[AC.studyUrl] || ""),
    studyProduct: String(row[AC.studyProduct] || ""),
    reviewTargetAction: String(row[AC.reviewTarget] || ""),
    actionReviewStatus: String(row[AC.reviewStatus] || ""),
    actionReviewReason: String(row[AC.reviewReason] || ""),
    sfLocationName: String(row[AC.sfName] || ""),
    sfAccountId: String(row[AC.sfId] || ""),
    startAt: String(row[AC.startAt] || ""),
    endAt: String(row[AC.endAt] || ""),
    salLostReason: String(row[AC.lostReason] || ""),
    salLostReasonDetail: String(row[AC.lostReasonDetail] || ""),
    proposedProducts: String(row[AC.products] || ""),
    createdTaido: String(row[AC.createdTaido] || ""),
    createdSal: String(row[AC.createdSal] || ""),
    customerName: String(row[AC.customerName] || "")
  };
}

// 同じ週の回答（回答IDが複数）を1つにまとめる。
// 1日分の保存はその日の行を置き換えるので、同じ日を2つの回答で保存していたら「その日を後から保存した回答」の内容を使う。
function mergeWeekResponses_(list) {
  const sorted = list.slice().sort((a, b) => b.submittedAt.getTime() - a.submittedAt.getTime());
  if (sorted.length === 1) return sorted[0];
  const ownerByDate = latestOwnerByDate_(sorted);
  const latest = sorted[0];
  const items = [];
  sorted.forEach(response => {
    response.items.forEach(item => {
      if (ownerByDate[item.dateKey] === response.responseId) items.push(item);
    });
  });
  items.sort((a, b) => String(a.dateKey).localeCompare(String(b.dateKey)));
  return {
    responseId: latest.responseId,
    submittedAt: latest.submittedAt,
    weekStart: latest.weekStart,
    name: latest.name,
    issues: (sorted.find(response => response.issues) || {}).issues || "",
    weeklyReview: (sorted.find(response => response.weeklyReview) || {}).weeklyReview || "",
    items: items
  };
}

// 日付ごとに、その日をいちばん後に保存した回答IDを返す（各回答の savedAtByDate：日付 → 保存時刻 を使う）
function latestOwnerByDate_(responses) {
  const owner = {};
  const ownerAt = {};
  responses.forEach(response => {
    Object.keys(response.savedAtByDate || {}).forEach(dateKey => {
      const savedAt = response.savedAtByDate[dateKey];
      if (!(dateKey in owner) || savedAt > ownerAt[dateKey]) {
        owner[dateKey] = response.responseId;
        ownerAt[dateKey] = savedAt;
      }
    });
  });
  return owner;
}

function buildHistoryPeriod_(now) {
  const currentMonthIndex = now.getMonth();
  const quarterStartMonth = Math.floor(currentMonthIndex / 3) * 3;
  const quarterStart = new Date(now.getFullYear(), quarterStartMonth, 1);
  const quarterEnd = new Date(now.getFullYear(), quarterStartMonth + 3, 0, 23, 59, 59, 999);
  const currentMonthStart = new Date(now.getFullYear(), currentMonthIndex, 1);
  const previousMonthStart = new Date(now.getFullYear(), currentMonthIndex - 1, 1);
  const currentWeekStart = getWeekStart_(now);
  const previousWeekStart = new Date(currentWeekStart.getTime() - 7 * 24 * 60 * 60 * 1000);
  const previousTwoWeeksStart = new Date(currentWeekStart.getTime() - 14 * 24 * 60 * 60 * 1000);
  return {
    quarterStart: quarterStart,
    quarterEnd: quarterEnd,
    previousMonthStart: previousMonthStart,
    previousTwoWeeksStart: previousTwoWeeksStart,
    quarterStartKey: formatHistoryDate_(quarterStart, "yyyy-MM-dd"),
    quarterEndKey: formatHistoryDate_(quarterEnd, "yyyy-MM-dd"),
    currentWeekKey: formatHistoryDate_(currentWeekStart, "yyyy-MM-dd"),
    previousWeekKey: formatHistoryDate_(previousWeekStart, "yyyy-MM-dd"),
    currentMonthKey: formatHistoryDate_(currentMonthStart, "yyyy-MM"),
    previousMonthKey: formatHistoryDate_(previousMonthStart, "yyyy-MM")
  };
}

function serializeHistoryPeriod_(period) {
  const now = new Date();
  const months = [];
  for (let month = period.quarterStart.getMonth(); month <= Math.min(period.quarterEnd.getMonth(), now.getMonth()); month++) {
    const date = new Date(period.quarterStart.getFullYear(), month, 1);
    months.push({ key: formatHistoryDate_(date, "yyyy-MM"), label: formatHistoryDate_(date, "yyyy年M月") });
  }
  const compareMonths = months.slice();
  if (!compareMonths.some(item => item.key === period.previousMonthKey)) {
    compareMonths.unshift({ key: period.previousMonthKey, label: formatHistoryDate_(period.previousMonthStart, "yyyy年M月") });
  }
  const weeks = [];
  let cursor = getWeekStart_(period.quarterStart);
  if (cursor < period.quarterStart) cursor = new Date(cursor.getTime() + 7 * 24 * 60 * 60 * 1000);
  const currentWeek = getWeekStart_(now);
  while (cursor <= currentWeek && cursor <= period.quarterEnd) {
    weeks.push({ key: formatHistoryDate_(cursor, "yyyy-MM-dd"), label: formatHistoryDate_(cursor, "M/dの週") });
    cursor = new Date(cursor.getTime() + 7 * 24 * 60 * 60 * 1000);
  }
  const comparisonWeeks = weeks.slice();
  [0, 1, 2].forEach(offset => {
    const date = new Date(currentWeek.getTime() - offset * 7 * 24 * 60 * 60 * 1000);
    const key = formatHistoryDate_(date, "yyyy-MM-dd");
    if (!comparisonWeeks.some(item => item.key === key)) comparisonWeeks.unshift({ key: key, label: formatHistoryDate_(date, "M/dの週") });
  });
  comparisonWeeks.sort((a, b) => b.key.localeCompare(a.key));
  return {
    quarterStartKey: period.quarterStartKey,
    quarterEndKey: period.quarterEndKey,
    quarterLabel: formatHistoryDate_(period.quarterStart, "yyyy年M月") + "〜" + formatHistoryDate_(period.quarterEnd, "M月"),
    currentWeekKey: period.currentWeekKey,
    previousWeekKey: period.previousWeekKey,
    currentMonthKey: period.currentMonthKey,
    previousMonthKey: period.previousMonthKey,
    months: months,
    compareMonths: compareMonths,
    weeks: comparisonWeeks
  };
}

function summarizeHistoryReports_(reports) {
  const summary = reports.reduce((result, report) => {
    result.taido += report.counts.taido || 0;
    result.sal += report.counts.sal || 0; // 帯同SAL
    result.salConfirmed += report.counts.salConfirmed || 0; // 帯同SALのうち日程調整済み
    result.salPending += report.counts.salPending || 0; // 帯同SALのうち日程調整中
    result.mtg += report.counts.mtg || 0;
    result.study += report.counts.study || 0;
    result.future += report.counts.future || 0;
    result.inbound += report.counts.inbound || 0;
    result.callSal += report.counts.callSal || 0; // 架電SAL
    result.exhibitionSal += report.counts.exhibitionSal || 0; // 展示会・セミナーSAL
    result.partnerSal += report.counts.partnerSal || 0; // 打合せで入力したSAL件数
    result.taidoClosed += report.counts.taidoClosed || 0; // 帯同のうち終了したもの（帯同数には含む）
    result.totalSal += report.counts.totalSal || 0; // 総SAL
    return result;
  }, { taido: 0, taidoClosed: 0, sal: 0, salConfirmed: 0, salPending: 0, mtg: 0, study: 0, future: 0, inbound: 0, callSal: 0, exhibitionSal: 0, partnerSal: 0, totalSal: 0 });
  summary.salRate = summary.taido > 0 ? Math.round(summary.sal / summary.taido * 100) : 0;
  return summary;
}

function getMyReportHistoryCacheKey_(userContext, period) {
  return "myReportHistory:v18:" + userContext.accountId + ":" + period.quarterStartKey;
}

function clearMyReportHistoryCache_(userContext, now) {
  const period = buildHistoryPeriod_(now || new Date());
  // 2026-11-06：1回の呼び出しでまとめて消す（以前は1つずつ4回）。SF拠点の「過去に選んだ拠点」も消して、次に開いたとき最新にする
  CacheService.getUserCache().removeAll([
    getMyReportHistoryCacheKey_(userContext, period),
    pendingSalCacheKey_(userContext),
    triggerCacheKey_(userContext),
    salCasesCacheKey_(userContext),
    sfHistoryCacheKey_(userContext)
  ]);
}

function buildHistoryReport_(response, weekKey) {
  const uniqueItems = deduplicateHistoryItems_(response.items);
  const counts = countHistoryItems_(uniqueItems);

  return {
    responseId: response.responseId,
    weekKey: weekKey,
    monthKey: Utilities.formatDate(response.weekStart, Session.getScriptTimeZone(), "yyyy-MM"),
    weekLabel: Utilities.formatDate(response.weekStart, Session.getScriptTimeZone(), "yyyy年M月d日の週"),
    submittedAtText: Utilities.formatDate(response.submittedAt, Session.getScriptTimeZone(), "M月d日 HH:mm"),
    counts: counts,
    issues: response.issues,
    weeklyReview: response.weeklyReview || "",
    items: uniqueItems
  };
}
function countHistoryItems_(items) {
  const counts = (items || []).reduce((result, item) => {
    const type = String(item.type || "");
    const name = String(item.scheduleName || "");
    // 2026-10-13：AE同席・AE商談・Syncは数えない（AE同席は「今週の帯同」として保存されているため、帯同数・SAL率に入らないようにする）
    if (isExcludedScheduleTitle_(name)) return result;
    const status = String(item.salStatus || "");
    const isSal = [SAL_STATUS_CONFIRMED, SAL_STATUS_PENDING].indexOf(status) >= 0;
    if (type === "今週の帯同") {
      result.taido++;   // 帯同数は、SAL化しなかった・終了した帯同も含む（帯同そのものは実施しているため）
      if (isSal) result.sal++;
      if (status === SAL_STATUS_CONFIRMED) result.salConfirmed++;   // 帯同SALの内訳：日程調整済み
      if (status === SAL_STATUS_PENDING) result.salPending++;       // 帯同SALの内訳：日程調整中
      if (SAL_STATUSES_CLOSED.indexOf(status) >= 0) result.taidoClosed++;
    } else if (type === "今週の勉強会") {
      result.study++;
    } else if (type === "インバウンドSAL") {
      if (isSal) result.inbound++;   // 2026-11-17：キャンセルにしたインバウンドSALは数えない
    } else if (type === "今週の打合せ") {
      result.mtg++;
      if (name.includes("【架電") || name.includes("【IS架電")) { if (isSal) result.callSal++; }
      if (name.includes("【展示会") || name.includes("【セミナー")) { if (isSal) result.exhibitionSal++; }
      if (!status) result.partnerSal += Math.max(0, Math.floor(Number(item.createdSal) || 0));   // 打合せの「SAL件数」
    } else if (type === "来週のパートナーへのアプローチ計画" || type === "来週の打診予定") {
      result.future++;
    }
    return result;
    // ae は 2026-10-13 以降、常に 0（js_myreport の表示を消すまで、画面が壊れないよう項目だけ残している）
    }, { taido: 0, taidoClosed: 0, sal: 0, salConfirmed: 0, salPending: 0, mtg: 0, study: 0, future: 0, inbound: 0, callSal: 0, exhibitionSal: 0, partnerSal: 0, ae: 0 });
  counts.totalSal = counts.sal + counts.inbound + counts.callSal + counts.exhibitionSal + counts.partnerSal;
  return counts;
}

// ==========================================================================
// ■SECTION 12. 月末の振り返り
//   月末の週（その月の最後の金曜日を含む週。2026-11-24 から）だけ、入力ページの「来週の打ち手」ページに「月末の振り返り」のボタンと入力欄を出します。
//   ボタンは、指示書（Googleドキュメント AI_PROMPT_DOC_IDS.month）と今月1か月分のデータ（getMonthlyReviewData）をまとめてコピーします。
//   入力した振り返りは、活動報告データ_v2 の「来週の打ち手」の行（月末の振り返り／月末の振り返り対象月）に保存します。
//   必須にするかは MONTHLY_REVIEW_REQUIRED（画面側 js_input の同名の定数と同じ値にする）。3層の分け方は MONTHLY_LAYERS。
// ==========================================================================

// ==========================================================================
// 月末の振り返り（月末の週だけ入力する。Geminiで作ったジャーナルを貼り付けて、週報と一緒に保存する）
// ・「月末の週」＝その月の最後の金曜日を含む週（2026-11-24 から。以前は月の最終日を含む週）。
// ・入力ページの「来週の打ち手」ページで、月末の週だけ ボタン「月末の振り返り」と入力欄を出す。
// ・ボタンは、指示書（Googleドキュメント AI_PROMPT_DOC_IDS.month）と、今月1か月分のデータ（getMonthlyReviewData）をまとめてコピーする。
// ・保存先：活動報告データ_v2 の「来週の打ち手」の行（列：月末の振り返り／月末の振り返り対象月）→ 分析_月末振り返り。
// ==========================================================================
// 月末の週は「月末の振り返り」を必須にする（false にすると任意）。画面側 js_input の MONTHLY_REVIEW_REQUIRED も同じ値にする
const MONTHLY_REVIEW_REQUIRED = true;

// 活動の3層（月末の指示書の「3層評価体系」と同じ）。種類（triggerKindOf_ の結果）をどの層に入れるか
const MONTHLY_LAYERS = {
  outcome:  ["帯同"],
  creation: ["打合せ", "個社検", "勉強会", "展示会", "セミナー", "架電"],
  relation: ["移動", "会食"]
};

function monthlyLayerOf_(kind) {
  // インバウンドSALは活動の層ではなく成果（SALそのもの）なので、3層には入れない
  if (kind === "インバウンドSAL") return "inbound";
  const layers = Object.keys(MONTHLY_LAYERS);
  for (let i = 0; i < layers.length; i++) {
    if (MONTHLY_LAYERS[layers[i]].indexOf(kind) >= 0) return layers[i];
  }
  return "other";
}

// 週（月曜〜日曜）が「月末の週」なら、その月の情報を返す。違えば null
// 2026-11-24：「月末の週」＝その月の最後の金曜日を含む週（週の月は金曜日で決める。入力ページの reportWeekMonth と同じ）。
//   以前は「月の最終日を含む週」だったため、11/30（月）のように月末が週の初めにあると、翌月分がほとんどの週（11/30〜12/4）になっていた。
function monthEndTargetOfWeek_(weekStart) {
  if (!weekStart) return null;
  const timezone = Session.getScriptTimeZone();
  const monday = getWeekStart_(weekStart);
  const friday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 4);
  const nextFriday = new Date(friday.getFullYear(), friday.getMonth(), friday.getDate() + 7);
  if (nextFriday.getMonth() === friday.getMonth()) return null;   // 来週の金曜日も同じ月 → 月末の週ではない
  const monthStart = new Date(friday.getFullYear(), friday.getMonth(), 1);
  const lastDay = new Date(friday.getFullYear(), friday.getMonth() + 1, 0);
  // その月の週（金曜日がその月に入る週）の月曜日の一覧。最初の週は、月の初日を含む週の金曜日が前の月なら、次の週から
  const weekKeys = [];
  let m = getWeekStart_(monthStart);
  if (new Date(m.getFullYear(), m.getMonth(), m.getDate() + 4).getMonth() !== friday.getMonth()) m = new Date(m.getFullYear(), m.getMonth(), m.getDate() + 7);
  for (; m.getTime() <= monday.getTime(); m = new Date(m.getFullYear(), m.getMonth(), m.getDate() + 7)) {
    weekKeys.push(Utilities.formatDate(m, timezone, "yyyy-MM-dd"));
  }
  return {
    monthKey: Utilities.formatDate(monthStart, timezone, "yyyy-MM"),
    monthLabel: (friday.getMonth() + 1) + "月",
    monthStart: monthStart,
    lastDay: lastDay,
    weekKeys: weekKeys
  };
}

// 保存の前に呼ぶ。月末の週なのに「月末の振り返り」が空なら止める（行を消す前に判定すること）
function assertMonthlyReviewFilled_(formData) {
  if (!MONTHLY_REVIEW_REQUIRED) return;
  const weekStart = resolveReportWeekStart_(formData && formData.reportWeekStart, new Date());
  if (!monthEndTargetOfWeek_(weekStart)) return;
  const detail = ((formData && formData.details) || []).filter(function(item) { return item.type === "来週の打ち手"; })[0];
  if (!detail || !String(detail.monthlyReview || "").trim()) {
    throw new Error("この週は月末の週です。「月末の振り返り」を入力してください。");
  }
}

// 月末の振り返りボタン用：今月1か月分のデータ（目標以外）を集計して返す。自分の報告だけが対象
function getMonthlyReviewData(weekKey) {
  const userContext = getCurrentUserContext_();
  const weekStart = parseWeekStartKey_(weekKey);
  const target = weekStart ? monthEndTargetOfWeek_(weekStart) : null;
  if (!target) return { isMonthEndWeek: false };
  const timezone = Session.getScriptTimeZone();
  const mondayKeyOf = function(dateKey) {
    const d = parseWeekStartKey_(dateKey);
    return d ? Utilities.formatDate(getWeekStart_(d), timezone, "yyyy-MM-dd") : "";
  };
  const reports = {};            // 週 → その週の「今週の振り返り」「来週の打ち手」（最新の回答）
  const latestByActivity = {};   // 活動ID → 最新の行
  const sheet = ensureActivityDataSheet_(getSS_());
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const firstRow = findFirstActivityRowBySubmittedAt_(sheet, parseWeekStartKey_(target.weekKeys[0]));
    if (firstRow <= lastRow) {
      sheet.getRange(firstRow, 1, lastRow - firstRow + 1, ACTIVITY_DATA_HEADERS.length).getValues().forEach(function(row) {
        const accountId = String(row[AC.email] || "").trim().toLowerCase().split("@")[0];
        if (accountId !== userContext.accountId) return;
        const type = String(row[AC.type] || "");
        if (type === "来週の打ち手") {
          const week = toValidDate_(row[AC.weekStart]);
          const key = week ? Utilities.formatDate(getWeekStart_(week), timezone, "yyyy-MM-dd") : "";
          const at = toValidDate_(row[AC.answeredAt]);
          const atMs = at ? at.getTime() : 0;
          if (key && (!reports[key] || atMs >= reports[key].atMs)) {
            reports[key] = {
              atMs: atMs,
              weeklyReview: String(row[AC.weeklyReview] || ""),
              nextAction: String(row[AC.nextAction] || row[AC.plannedDetail] || ""),
              // 旧項目「前週の打ち手の振り返り」（今は入力欄が無いが、過去の週報には残っている）：前週に立てた打ち手と、その実施状況・未実施理由
              reviewTarget: String(row[AC.reviewTarget] || ""),
              reviewStatus: String(row[AC.reviewStatus] || ""),
              reviewReason: String(row[AC.reviewReason] || "")
            };
          }
          return;
        }
        if (["今週の帯同", "今週の勉強会", "今週の打合せ", "インバウンドSAL"].indexOf(type) < 0) return;
        if (isExcludedScheduleTitle_(row[AC.title])) return;
        const activityId = String(row[AC.activityId] || "");
        if (activityId) latestByActivity[activityId] = row;
      });
    }
  }
  const weekStats = {};
  // 2026-10-28：SALの数え方をマイ週報（countHistoryItems_）と同じにする。SAL化＝「日程調整中」「日程調整済み」。
  // 以前は「帯同の調整済み＋インバウンド」だけで、展示会・セミナー・架電のSAL、帯同の調整中が週ごとの推移に入っていなかった。
  // stats.sal：その週のSAL合計（帯同・展示会/セミナー/架電のSAL化＋インバウンド＋打合せのSAL件数）
  target.weekKeys.forEach(function(key) { weekStats[key] = { taido: 0, salConfirmed: 0, sal: 0, outcome: 0, creation: 0, relation: 0 }; });
  const byKind = {};
  const layers = { outcome: 0, creation: 0, relation: 0, other: 0 };   // インバウンドSALは3層に入れない（byKind と totals にだけ出す）
  let taido = 0, salConfirmed = 0, salPending = 0, taidoClosed = 0, inboundSal = 0, partnerSal = 0, exhibitionSal = 0, callSal = 0;
  const countedEvents = {};   // 展示会・架電は顧客ごとに行があるので、活動の件数は「日付＋予定名」で1件に数える
  Object.keys(latestByActivity).forEach(function(activityId) {
    const row = latestByActivity[activityId];
    const dateKey = weeklyEntryDateKey_(row[AC.date]);
    if (dateKey.slice(0, 7) !== target.monthKey) return;   // 月の外（月末の週の、翌月の日）は数えない
    const type = String(row[AC.type] || "");
    const title = String(row[AC.title] || "");
    const kind = type === "インバウンドSAL" ? "インバウンドSAL" : triggerKindOf_(type, row[AC.title]);
    const layer = monthlyLayerOf_(kind);
    const stats = weekStats[mondayKeyOf(dateKey)];
    const eventKey = type + "|" + dateKey + "|" + normalizeScheduleDedupKey_(title.split("｜")[0]);
    if (type !== "今週の打合せ" || title.indexOf("｜") < 0 || !countedEvents[eventKey]) {
      countedEvents[eventKey] = true;
      byKind[kind] = (byKind[kind] || 0) + 1;
      if (layer !== "inbound") layers[layer]++;   // インバウンドSALは3層に入れない
      if (stats && stats[layer] !== undefined) stats[layer]++;
    }
    const status = normalizeSalStatus_(row[AC.salStatus], row[AC.salFlag] === true || String(row[AC.salFlag]).toLowerCase() === "true");
    const isSal = isSalCountedStatus_(status);
    if (type === "今週の帯同" && kind === "帯同") {
      taido++;
      if (stats) stats.taido++;
      if (status === SAL_STATUS_CONFIRMED) { salConfirmed++; if (stats) stats.salConfirmed++; }
      else if (status === SAL_STATUS_PENDING) salPending++;
      else if (SAL_STATUSES_CLOSED.indexOf(status) >= 0) taidoClosed++;
      if (isSal && stats) stats.sal++;
    }
    if (type === "インバウンドSAL" && isSal) { inboundSal++; if (stats) { stats.salConfirmed++; stats.sal++; } }   // 2026-11-17：キャンセルは数えない
    if (type === "今週の打合せ") {
      if (title.indexOf("【架電") >= 0 || title.indexOf("【IS架電") >= 0) { if (isSal) { callSal++; if (stats) stats.sal++; } }
      if (title.indexOf("【展示会") >= 0 || title.indexOf("【セミナー") >= 0) { if (isSal) { exhibitionSal++; if (stats) stats.sal++; } }
      if (!String(row[AC.salStatus] || "")) {
        const created = toCountOrBlank_(row[AC.createdSal]);
        if (created !== "") { partnerSal += created; if (stats) stats.sal += created; }
      }
    }
  });
  return {
    isMonthEndWeek: true,
    monthKey: target.monthKey,
    monthLabel: target.monthLabel,
    totals: {
      taido: taido, salConfirmed: salConfirmed, salPending: salPending, taidoClosed: taidoClosed, inboundSal: inboundSal, partnerSal: partnerSal,
      exhibitionSal: exhibitionSal, callSal: callSal,
      totalSal: salConfirmed + salPending + inboundSal + exhibitionSal + callSal + partnerSal
    },
    byKind: byKind,
    layers: layers,
    // 月末の週が翌月にかかるとき、翌月に回した最初の日（例：10/1）。「来月の活動は含めていません」の案内に使う
    excludedFrom: (function() {
      const lastMonday = parseWeekStartKey_(target.weekKeys[target.weekKeys.length - 1]);
      const lastSunday = new Date(lastMonday.getFullYear(), lastMonday.getMonth(), lastMonday.getDate() + 6);
      if (lastSunday.getTime() <= target.lastDay.getTime()) return "";
      const next = new Date(target.lastDay.getFullYear(), target.lastDay.getMonth(), target.lastDay.getDate() + 1);
      // 来月に回る日が土日だけなら、報告する活動はないので案内しない（例：月末が金曜・土曜）
      if (next.getDay() === 0 || next.getDay() === 6) return "";
      return (next.getMonth() + 1) + "/" + next.getDate();
    })(),
    weeks: target.weekKeys.map(function(key) {
      const monday = parseWeekStartKey_(key);
      const sunday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 6);
      const from = monday.getTime() < target.monthStart.getTime() ? target.monthStart : monday;
      const to = sunday.getTime() > target.lastDay.getTime() ? target.lastDay : sunday;
      const partial = from.getTime() !== monday.getTime() || to.getTime() !== sunday.getTime();
      const md = function(d) { return (d.getMonth() + 1) + "/" + d.getDate(); };
      const report = reports[key];
      return {
        weekKey: key,
        // 2026-10-28：月の振り返りなので、見出しは「その月の中の期間」にする（例：10/1〜10/4）。以前は「9/28の週」のように前月から始まって見えた
        label: md(from) + "〜" + md(to),
        // 月をまたぐ週は、どの週報の分かを添える（例：9/28の週の週報のうち10月分）
        rangeNote: partial ? md(monday) + "の週の週報のうち" + target.monthLabel + "分" : "",
        hasReport: Boolean(report),   // その週の「来週の打ち手」まで提出されているか
        weeklyReview: report ? report.weeklyReview : "",
        nextAction: report ? report.nextAction : "",
        previousActionTarget: report ? report.reviewTarget : "",
        previousActionStatus: report ? report.reviewStatus : "",
        previousActionReason: report ? report.reviewReason : "",
        stats: weekStats[key]
      };
    })
  };
}

// ==========================================================================
// ■SECTION 13. アクションプラン（Docs）
//   チームごとのGoogleドキュメントから、ログイン中の人のタブ（月・週）を探して「重点施策」を取り出します。
// ==========================================================================

function authorizeGoogleDocsAccess() {
  const document = DocumentApp.openById(ACTION_PLAN_DOC_ID);
  return "認証完了：" + document.getName();
}

function getMyActionPlan(forceRefresh) {
  return getActionPlanForUser_(getCurrentUserContext_(), Boolean(forceRefresh));
}

// 2026-10-21：アクションプランは、管理者のトリガー（refreshAiPromptCache から refreshActionPlanCache を呼ぶ。1時間ごと）が
// 隠しシート「アクションプランキャッシュ」に、一人ずつ取り出した結果を写しておく。
// メンバーはドキュメントを開かずにシートから読むため、ドキュメントの共有・承認がいらない（AI指示書キャッシュと同じ考え方）。
// 読み方（日付の見出し → 見出し5＋人物スマートチップ）は全チャネル共通で、今までと同じ findPersonalActionPlanInTabs_。
const ACTION_PLAN_CACHE_SHEET = "アクションプランキャッシュ";
const ACTION_PLAN_CACHE_HEADERS = ["メール（@の前）", "チャネルキー", "氏名", "結果(JSON)", "更新日時", "メモ"];
const ACTION_PLAN_CACHE_CELL_LIMIT = 45000;   // 1セルは5万文字まで

function getActionPlanForUser_(userContext, forceRefresh) {
  const docId = ACTION_PLAN_DOC_BY_TEAM[userContext.teamKey || ""];
  if (!userContext.email || !docId) {
    return { available: false, message: "アクションプランは対象チームのみ利用できます。" };
  }
  const sheet = getSS_().getSheetByName(ACTION_PLAN_CACHE_SHEET);
  // シートがまだ無いとき（管理者が最初の refreshAiPromptCache を実行する前）だけ、今までどおりドキュメントを直接読む
  if (!sheet) return readActionPlanDirect_(userContext, docId);
  const hit = readActionPlanCacheMap_(sheet)[actionPlanEmailKey_(userContext.email)];
  if (!hit || !hit.json) {
    return { available: false, message: "アクションプランが見つかりませんでした。ドキュメントの日付の見出しと、自分の見出し（見出し5＋人物スマートチップ）を確認してください。" };
  }
  try {
    return JSON.parse(hit.json);
  } catch (error) {
    return { available: false, message: "アクションプランを読み込めませんでした。管理者に連絡してください。" };
  }
}

// 今までの読み方（本人の権限でドキュメントを読む）。シートができる前の予備
function readActionPlanDirect_(userContext, docId) {
  try {
    return buildActionPlanResult_(getPersonalActionPlanFromDocsApi_(userContext, docId));
  } catch (error) {
    return { available: false, message: "アクションプランを取得できませんでした：" + error.toString() };
  }
}

// 取り出した内容 → 画面に返す形（今までの getActionPlanForUser_ の中身と同じ）
function buildActionPlanResult_(extracted) {
  if (!extracted || (!extracted.text && !extracted.tableText)) {
    return { available: false, message: "最新の日付の見出しの下に、自分の見出し（見出し5＋人物スマートチップ）が見つかりませんでした。" };
  }
  const planText = (extracted.tableText ? extracted.tableText + "\n\n" : "") + extractActionPlanFocusText_(extracted.text || "");
  const digest = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, (extracted.tableText || "") + (extracted.text || ""), Utilities.Charset.UTF_8)
  );
  return {
    available: true,
    sourceDate: extracted.sourceDate,
    sourceTitle: extracted.sourceTitle,
    tabTitle: extracted.tabTitle,
    docUpdatedAtText: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy年M月d日 HH:mm"),
    text: planText,
    contentHash: digest
  };
}

/**
 * 【管理者が実行】全チャネル・全員分のアクションプランを読み直して、隠しシートに写す。
 * ふだんは refreshAiPromptCache（1時間ごとのトリガー）の最後に自動で呼ばれる。
 * ドキュメントを直してすぐ反映したいときは、これ（または refreshAiPromptCache）を手で実行する。
 * 管理者が ACTION_PLAN_DOC_BY_TEAM の全ドキュメントを閲覧できること。
 */
function refreshActionPlanCache() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return "アクションプラン：ほかの更新が実行中のため、今回はスキップしました。";
  try {
    const ss = getSS_();
    let sheet = ss.getSheetByName(ACTION_PLAN_CACHE_SHEET);
    if (!sheet) sheet = ss.insertSheet(ACTION_PLAN_CACHE_SHEET);
    const width = ACTION_PLAN_CACHE_HEADERS.length;
    const lastRow = sheet.getLastRow();
    const previous = readActionPlanCacheMap_(sheet);   // 読めなかった人は、前回の内容を残す
    const tabsByDoc = {};     // ドキュメントは1つにつき1回だけ取りに行く
    const docErrors = {};
    const rows = [];
    let ok = 0, notFound = 0, failed = 0;

    listActionPlanMembers_().forEach(function(member) {
      const docId = ACTION_PLAN_DOC_BY_TEAM[member.teamKey];
      let json = "";
      let note = "";
      try {
        if (docErrors[docId]) throw new Error(docErrors[docId]);
        if (!tabsByDoc[docId]) {
          try {
            tabsByDoc[docId] = fetchActionPlanTabs_(docId);
          } catch (error) {
            docErrors[docId] = error.message;
            throw error;
          }
        }
        const result = buildActionPlanResult_(findPersonalActionPlanInTabs_(tabsByDoc[docId], member));
        json = JSON.stringify(result);
        if (json.length > ACTION_PLAN_CACHE_CELL_LIMIT) {
          result.text = String(result.text || "").slice(0, ACTION_PLAN_CACHE_CELL_LIMIT - 5000) + "\n（以下、長いため省略）";
          json = JSON.stringify(result);
        }
        if (result.available) ok++; else { notFound++; note = "本人の欄が見つかりません"; }
      } catch (error) {
        failed++;
        const old = previous[member.accountId];
        note = "読み込みエラー：" + error.message + (old ? "（前回の内容を残しました）" : "");
        json = old ? old.json : JSON.stringify({ available: false, message: "アクションプランを取得できませんでした。管理者に連絡してください。" });
      }
      rows.push([member.accountId, member.teamKey, member.name, json, new Date(), note]);
    });

    // 空にしてから書くと、その一瞬に読んだ人がエラーになるため、上書きしてから余った行だけ消す
    sheet.getRange(1, 1, 1, width).setValues([ACTION_PLAN_CACHE_HEADERS]).setFontWeight("bold");
    if (rows.length) {
      sheet.getRange(2, 1, rows.length, 1).setNumberFormat("@");
      sheet.getRange(2, 4, rows.length, 1).setNumberFormat("@");
      sheet.getRange(2, 1, rows.length, width).setValues(rows);
    }
    const extraStart = rows.length + 2;
    if (lastRow >= extraStart) sheet.getRange(extraStart, 1, lastRow - extraStart + 1, width).clearContent();
    sheet.setFrozenRows(1);
    if (!sheet.isSheetHidden()) sheet.hideSheet();
    const message = (failed ? "NG" : "OK") + " アクションプラン：" + rows.length + "人（取得 " + ok + "／欄なし " + notFound + "／エラー " + failed + "）";
    console.log(message);
    return message;
  } finally {
    lock.releaseLock();
  }
}

function readActionPlanCacheMap_(sheet) {
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues().forEach(function(r) {
    const key = String(r[0] || "").trim().toLowerCase();
    if (key) map[key] = { json: String(r[3] || ""), updatedAt: r[4] };
  });
  return map;
}

// メンバー管理から、ACTION_PLAN_DOC_BY_TEAM にあるチャネルの人を並べる（利用終了した人は除く）
function listActionPlanMembers_() {
  const sheet = getSS_().getSheetByName(MEMBER_MASTER_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getDisplayValues();
  const head = values[0].map(function(v) { return String(v).trim(); });
  const iTeam = head.indexOf("チャネルキー");
  const iName = head.indexOf("氏名");
  const iMail = head.indexOf("メールアドレス");
  const iEnd = head.indexOf("利用終了日");
  const today = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd");
  const seen = {};
  const list = [];
  values.slice(1).forEach(function(r) {
    const teamKey = String(r[iTeam] || "").trim().toLowerCase();
    const email = String(r[iMail] || "").trim().toLowerCase();
    if (!email || !ACTION_PLAN_DOC_BY_TEAM[teamKey]) return;
    const end = iEnd >= 0 ? String(r[iEnd] || "").trim().replace(/\//g, "-") : "";
    if (end && end < today) return;
    const accountId = actionPlanEmailKey_(email);
    if (seen[accountId]) return;
    seen[accountId] = true;
    list.push({ email: email, name: String(r[iName] || "").trim(), teamKey: teamKey, accountId: accountId });
  });
  return list;
}

// メールは「@の前」で照合する（freee.co.jp と c-fo.com の違いを吸収。人物チップの照合と同じ）
function actionPlanEmailKey_(email) {
  return String(email || "").trim().toLowerCase().split("@")[0];
}

function getPersonalActionPlanFromDocsApi_(userContext, docId) {
  return findPersonalActionPlanInTabs_(fetchActionPlanTabs_(docId), userContext);
}

// Docs API でドキュメント（全タブ）を取ってくる（今までの getPersonalActionPlanFromDocsApi_ の前半と同じ）
function fetchActionPlanTabs_(docId) {
  const url = "https://docs.googleapis.com/v1/documents/" + encodeURIComponent(docId) + "?includeTabsContent=true";
  const response = UrlFetchApp.fetch(url, {
    method: "get",
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  const statusCode = response.getResponseCode();
  if (statusCode < 200 || statusCode >= 300) {
    throw new Error("Google Docs API応答 " + statusCode + "：" + response.getContentText().slice(0, 300));
  }
  const document = JSON.parse(response.getContentText());
  const tabBodies = flattenDocsApiTabs_(document.tabs || [], []);
  if (!tabBodies.length && document.body) {
    tabBodies.push({ tabTitle: document.title || "本文", content: document.body.content || [] });
  }
  return tabBodies;
}

// 取ってきたタブから、本人の最新の欄を探す（今までの getPersonalActionPlanFromDocsApi_ の後半と同じ。読み方は変えていない）
function findPersonalActionPlanInTabs_(tabBodies, userContext) {
  const accountId = String(userContext.accountId || "").toLowerCase();
  const todayEnd = new Date();
  todayEnd.setHours(23, 59, 59, 999);
  const candidates = [];


  tabBodies.forEach(tabBody => {
    const content = tabBody.content || [];
    const dateMarkers = [];
    content.forEach((block, blockIndex) => {
      const paragraph = block.paragraph;
      if (!paragraph) return;
      const styleType = String((paragraph.paragraphStyle || {}).namedStyleType || "");
      const meta = parseDocsApiParagraph_(paragraph);
      const resolvedDate = meta.date || parseActionPlanDateFromTitle_(meta.text);
      if (resolvedDate && /^HEADING_/.test(styleType) && resolvedDate.getTime() <= todayEnd.getTime()) {
        dateMarkers.push({ blockIndex: blockIndex, date: resolvedDate, title: meta.text || formatHistoryDate_(resolvedDate, "yyyy年M月d日") });
      }
    });


    dateMarkers.forEach((marker, markerIndex) => {
      const sectionEnd = markerIndex + 1 < dateMarkers.length ? dateMarkers[markerIndex + 1].blockIndex : content.length;
      let personStart = -1;
      let personName = userContext.name || accountId;

      // ① 人物の開始位置を探す（見出し5 ＋ スマートチップ）
      for (let blockIndex = marker.blockIndex + 1; blockIndex < sectionEnd; blockIndex++) {
        const paragraph = content[blockIndex].paragraph;
        if (!paragraph) continue;
        const styleType = String((paragraph.paragraphStyle || {}).namedStyleType || "");

        if (!/^HEADING_5$/.test(styleType)) continue;

        const meta = parseDocsApiParagraph_(paragraph);
        const matchedPerson = meta.persons.find(person =>
          String(person.email || "").toLowerCase().split("@")[0] === accountId
        );
        if (matchedPerson) {
          personStart = blockIndex;
          personName = matchedPerson.name || personName;
          break;
        }
      }


      if (personStart < 0) return;
      let personEnd = sectionEnd;

      // ② 人物の終了位置を探す
      for (let blockIndex = personStart + 1; blockIndex < sectionEnd; blockIndex++) {
        const paragraph = content[blockIndex].paragraph;
        if (!paragraph) continue;
        const styleType = String((paragraph.paragraphStyle || {}).namedStyleType || "");

        // 次のセクション（見出し4）が来たら、その人のデータは終了
        if (/^HEADING_4$/.test(styleType)) {
          personEnd = blockIndex;
          break;
        }

        // 次の人物（見出し5 ＋ スマートチップ）が来たら、その人のデータは終了
        if (/^HEADING_5$/.test(styleType)) {
          const meta = parseDocsApiParagraph_(paragraph);
          if (meta.persons.length) {
            personEnd = blockIndex;
            break;
          }
        }
      }


      const lines = [];
      const tableLines = [];
      for (let blockIndex = personStart + 1; blockIndex < personEnd; blockIndex++) {
        const block = content[blockIndex];
        const blockText = docsApiStructuralElementText_(block);
        if (!blockText) continue;
        if (block.table) tableLines.push(blockText); else lines.push(blockText);
      }
      const narrativeText = lines.join("\n").replace(/\u000b/g, "\n").trim();
      const tableText = tableLines.join("\n\n").trim();
      if (!narrativeText && !tableText) return;

      candidates.push({
        date: marker.date,
        sourceDate: formatHistoryDate_(marker.date, "yyyy-MM-dd"),
        sourceTitle: marker.title,
        tabTitle: tabBody.tabTitle + "／" + personName,
        tableText: tableText,
        text: narrativeText
      });
    });
  });

  candidates.sort((a, b) => b.date.getTime() - a.date.getTime());
  return candidates.length ? candidates[0] : null;
}

function flattenDocsApiTabs_(tabs, result) {
  (tabs || []).forEach(tab => {
    const properties = tab.tabProperties || {};
    const body = tab.documentTab && tab.documentTab.body;
    if (body) result.push({ tabTitle: properties.title || "タブ", content: body.content || [] });
    if (tab.childTabs && tab.childTabs.length) flattenDocsApiTabs_(tab.childTabs, result);
  });
  return result;
}

function parseDocsApiParagraph_(paragraph) {
  const textParts = [];
  const persons = [];
  let date = null;
  (paragraph.elements || []).forEach(element => {
    if (element.textRun && element.textRun.content) textParts.push(element.textRun.content);
    if (element.richLink && element.richLink.richLinkProperties) {
      textParts.push(element.richLink.richLinkProperties.title || "");
    }
    if (element.person && element.person.personProperties) {
      const properties = element.person.personProperties;
      persons.push({ name: properties.name || "", email: properties.email || "" });
      textParts.push(properties.name || "");
    }
    if (element.dateElement && element.dateElement.dateElementProperties) {
      const properties = element.dateElement.dateElementProperties;
      const parsed = toValidDate_(properties.timestamp);
      if (parsed) date = parsed;
      textParts.push(properties.displayText || (parsed ? formatHistoryDate_(parsed, "yyyy年M月d日") : ""));
    }
  });
  return { text: textParts.join("").replace(/\n/g, "").trim(), persons: persons, date: date };
}

function docsApiStructuralElementText_(block) {
  if (!block) return "";
  if (block.paragraph) return parseDocsApiParagraph_(block.paragraph).text;
  if (block.table) {
    const rows = block.table.tableRows || [];
    return rows.map(row => (row.tableCells || []).map(cell =>
      (cell.content || []).map(docsApiStructuralElementText_).filter(Boolean).join(" ")
    ).join(" | ")).filter(Boolean).join("\n");
  }
  if (block.tableOfContents) {
    return (block.tableOfContents.content || []).map(docsApiStructuralElementText_).filter(Boolean).join("\n");
  }
  return "";
}

function collectActionPlanTabs_(tabs, inheritedDate, inheritedDateTitle, result) {
  (tabs || []).forEach(tab => {
    const title = String(tab.getTitle ? tab.getTitle() : "");
    const ownDate = parseActionPlanDateFromTitle_(title);
    const activeDate = ownDate || inheritedDate;
    const dateTitle = ownDate ? title : inheritedDateTitle;
    result.push({
      tab: tab,
      title: title,
      date: activeDate,
      dateKey: activeDate ? Utilities.formatDate(activeDate, Session.getScriptTimeZone(), "yyyy-MM-dd") : "",
      dateTitle: dateTitle || ""
    });
    const children = tab.getChildTabs ? tab.getChildTabs() : [];
    if (children && children.length) collectActionPlanTabs_(children, activeDate, dateTitle, result);
  });
  return result;
}

function parseActionPlanDateFromTitle_(title) {
  const match = String(title || "").match(/(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日/);
  if (!match) return null;
  const date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  return isNaN(date.getTime()) ? null : date;
}

function normalizeActionPlanTabName_(value) {
  return String(value || "")
    .replace(/[（(][^）)]*[）)]/g, " ")
    .replace(/[^A-Za-z0-9一-龠ぁ-んァ-ヶ]+/g, " ")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function findActionPlanPersonTab_(entries, expectedTabName, userContext) {
  const targets = [expectedTabName, userContext.name].map(normalizeActionPlanTabName_).filter(Boolean);
  const exact = entries.find(entry => targets.indexOf(normalizeActionPlanTabName_(entry.title)) >= 0);
  if (exact) return exact;
  const accountTokens = String(userContext.accountId || "").split("-").filter(token => token.length > 1);
  return entries.find(entry => {
    const normalized = normalizeActionPlanTabName_(entry.title);
    return accountTokens.length >= 2 && accountTokens.every(token => normalized.indexOf(token) >= 0);
  }) || null;
}

function normalizeActionPlanMarkerLine_(value) {
  return String(value || "")
    .replace(/[​-‍﻿]/g, "")
    .replace(/^[\s・●○■□◆◇▶▷►▸\-–—]+/, "")
    .replace(/[（(][^）)]*[）)]/g, "")
    .replace(/\s+/g, "")
    .trim()
    .toLowerCase();
}

function findActionPlanTextInEntries_(entries, expectedTabName, userContext) {
  const candidateMarkers = [expectedTabName, userContext.name]
    .map(normalizeActionPlanMarkerLine_)
    .filter(Boolean);
  const allMemberMarkers = [];
  (getTeamsConfig_().chigin || []).forEach(member => allMemberMarkers.push(normalizeActionPlanMarkerLine_(member.name)));
  Object.keys(ACTION_PLAN_TAB_NAME_BY_EMAIL).forEach(email =>
    allMemberMarkers.push(normalizeActionPlanMarkerLine_(ACTION_PLAN_TAB_NAME_BY_EMAIL[email]))
  );
  const markerSet = {};
  allMemberMarkers.filter(Boolean).forEach(marker => markerSet[marker] = true);
  for (let i = 0; i < entries.length; i++) {
    const entry = entries[i];
    const bodyText = getActionPlanTabText_(entry.tab);
    if (!bodyText) continue;
    const lines = String(bodyText).replace(/\r\n/g, "\n").split("\n");
    let startLine = -1;
    for (let lineIndex = 0; lineIndex < lines.length; lineIndex++) {
      const normalizedLine = normalizeActionPlanMarkerLine_(lines[lineIndex]);
      if (candidateMarkers.indexOf(normalizedLine) >= 0) {
        startLine = lineIndex;
        break;
      }
    }
    if (startLine < 0) continue;
    let endLine = lines.length;
    for (let lineIndex = startLine + 1; lineIndex < lines.length; lineIndex++) {
      const normalizedLine = normalizeActionPlanMarkerLine_(lines[lineIndex]);
      if (markerSet[normalizedLine] && candidateMarkers.indexOf(normalizedLine) < 0) {
        endLine = lineIndex;
        break;
      }
    }
    const personalText = lines.slice(startLine, endLine).join("\n").trim();
    if (personalText) {
      return {
        text: personalText,
        tabTitle: entry.title || "議事録",
        dateTitle: entry.dateTitle || ""
      };
    }
  }
  return null;
}

function getActionPlanTabText_(tab) {
  if (!tab || typeof tab.asDocumentTab !== "function") return "";
  try {
    return tab.asDocumentTab().getBody().getText() || "";
  } catch (error) {
    return "";
  }
}

function extractActionPlanFocusText_(fullText) {
  const text = String(fullText || "").replace(/\r\n/g, "\n").trim();
  const markers = [
    "業績（実績／着地見込）",
    "業績(実績/着地見込)",
    "現状実績",
    "今期の進め方",
    "要因分析",
    "Good",
    "Gap",
    "打ち手"
  ];
  let start = -1;
  markers.forEach(marker => {
    const index = text.indexOf(marker);
    if (index >= 0 && (start < 0 || index < start)) start = index;
  });
  const focused = start >= 0 ? text.slice(start) : text;
  return focused.slice(0, 24000);
}

// ==========================================================================
// ■SECTION 14. AI指示書（Gemini）
//   「来週の打ち手」「今週の振り返り」でGeminiに貼る指示書を、Googleドキュメントから読み込みます（10分キャッシュ）。
// ==========================================================================

// 「今週の打ち手」振り返り用データの生成
function generateWeeklyReviewData(responseId) {
  const userContext = getCurrentUserContext_();
  const ss = getSS_();
  const sheet = ensureActivityDataSheet_(ss);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error("データがありません");
  const rows = sheet.getRange(2, 1, lastRow - 1, ACTIVITY_DATA_HEADERS.length).getValues();
  // 2026-10-27：以前は活動（items）を空のまま渡していたため、件数が必ず0になっていた。その回答の行をすべて集める
  let response = null;
  rows.forEach(row => {
    if (String(row[AC.responseId] || "") !== String(responseId || "")) return;
    if (!response) {
      response = {
        responseId: String(row[AC.responseId]),
        submittedAt: toValidDate_(row[AC.answeredAt]) || new Date(0),
        weekStart: toValidDate_(row[AC.weekStart]),
        issues: "",
        weeklyReview: "",
        items: []
      };
    }
    if (!response.issues && row[AC.issues]) response.issues = String(row[AC.issues]);
    if (!response.weeklyReview && row[AC.weeklyReview]) response.weeklyReview = String(row[AC.weeklyReview]);
    const type = String(row[AC.type] || "");
    if (type && type !== "報告のみ" && !isExcludedScheduleTitle_(row[AC.title])) response.items.push(historyItemFromRow_(row));
  });
  if (!response || !response.weekStart) return "";
  // 以前は存在しない関数（buildHistoryAiText_）を呼んでいたため、実行するとエラーになっていた。件数の要約を文字で返す
  const report = buildHistoryReport_(response, formatHistoryDate_(response.weekStart, "yyyy-MM-dd"));
  const c = report.counts;
  return [
    report.weekLabel + "（" + report.submittedAtText + " 保存）",
    "・帯同実施数: " + c.taido + "件（SAL獲得: " + c.sal + "件）",
    "・勉強会実施数: " + c.study + "件",
    "・パートナー接点数: " + c.mtg + "件（SAL獲得: 展示会・セミナー " + c.exhibitionSal + "件／架電 " + c.callSal + "件／打合せ " + c.partnerSal + "件）",
    "・インバウンドSAL数: " + c.inbound + "件",
    "・SAL獲得数（合計）: " + c.totalSal + "件",
    report.weeklyReview ? "・今週の振り返り: " + report.weeklyReview : ""
  ].filter(Boolean).join("\n");
}

// ==========================================
// AI川西さんプロンプト（Google Docs連携）
// ==========================================
const AI_PROMPT_DOC_IDS = {
  // 2026-11-06：「今週の振り返り」「来週の打ち手」を1つにまとめた指示書（入力ページのボタン「今週の振り返り＆来週の打ち手」が使う）。
  // 指示書を別のドキュメントに替えるときは、ここのIDを差し替える（URLの /d/ と /edit の間の文字列）。差し替えたら refreshAiPromptCache を1回実行
  weekly: "17q30fTtxMz_ULJ_KoUg0jM5cJhmRm5Bw11dB78pEdDg",  // AI川西式・週次振り返り＆翌週推進コーチ（2026-11-06）
  next: "1EjBZXoWYv7VvsisWZAi8-jkQTa_dKYRBR-vN6XpIpNY",    // 【来週】 AI川西式・推進コーチ（2026-11-06 以降、画面からは使っていない）
  review: "1giCSuD-gihsvcJQ9K5DR69rfFZ9xvse2Mk26VbTAm1E",  // 【今週】AI川西式・推進コーチ（2026-11-06 以降、画面からは使っていない）
  month: "1l46RDOl2VHZQr13ihFcEa4Cih8OJfwK4ccEpi7E8DpI"   // 【月末】AI川西式・推進コーチ
};

// 2026-10-13：指示書は、管理者のトリガー（refreshAiPromptCache）が隠しシートに写しておく。
// メンバーはドキュメントを開かずにシートから読むため、ドキュメントの承認・共有がいらない。
const AI_PROMPT_CACHE_SHEET = "AI指示書キャッシュ";
const AI_PROMPT_CACHE_CHUNK = 45000;   // 1セルは5万文字までなので、長い指示書は分けて入れる


/**
 * 【管理者が実行】指示書を読み直して、隠しシート「AI指示書キャッシュ」に写す（トリガーで1時間ごと）。
 * 指示書を直してすぐ反映したいときは、これを手で実行する。
 */
function refreshAiPromptCache() {
  const ss = getSS_();
  let sheet = ss.getSheetByName(AI_PROMPT_CACHE_SHEET);
  if (!sheet) sheet = ss.insertSheet(AI_PROMPT_CACHE_SHEET);
  const header = ["種別", "分割番号", "ドキュメントID", "ドキュメント名", "本文", "更新日時"];
  const width = header.length;
  const lastRow = sheet.getLastRow();
  const oldRows = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, width).getValues() : [];
  const now = new Date();
  const rows = [];
  const results = [];
  Object.keys(AI_PROMPT_DOC_IDS).forEach(function(type) {
    const docId = AI_PROMPT_DOC_IDS[type];
    try {
      const doc = DocumentApp.openById(docId);
      const text = doc.getBody().getText().trim();
      if (!text) throw new Error("ドキュメント本文が空です。");
      for (let i = 0, part = 0; i < text.length; i += AI_PROMPT_CACHE_CHUNK, part++) {
        rows.push([type, part, docId, doc.getName(), text.slice(i, i + AI_PROMPT_CACHE_CHUNK), now]);
      }
      results.push("OK " + type + "：" + doc.getName() + "（" + text.length + "文字）");
    } catch (error) {
      // 読めなかった指示書は、前回写した内容を残す（画面が止まらないように）
      oldRows.filter(function(r) { return r[0] === type; }).forEach(function(r) { rows.push(r); });
      results.push("NG " + type + "：" + error.message + "（前回の内容を残しました）");
    }
  });
  // 空にしてから書くと、その一瞬に読んだ人がエラーになるため、上書きしてから余った行だけ消す
  sheet.getRange(1, 1, 1, width).setValues([header]).setFontWeight("bold");
  if (rows.length) {
    sheet.getRange(2, 5, rows.length, 1).setNumberFormat("@"); // 本文が「=」で始まっても数式にしない
    sheet.getRange(2, 1, rows.length, width).setValues(rows);
  }
  const extraStart = rows.length + 2;
  if (lastRow >= extraStart) sheet.getRange(extraStart, 1, lastRow - extraStart + 1, width).clearContent();
  sheet.setFrozenRows(1);
  if (!sheet.isSheetHidden()) sheet.hideSheet();
  // 画面側のキャッシュを消して、次のコピーから新しい内容を使う
  CacheService.getScriptCache().removeAll(Object.keys(AI_PROMPT_DOC_IDS).map(function(type) { return "aiPrompt:v2:" + type; }));
  // ★2026-10-21：同じトリガーで、アクションプラン（全チャネル・全員分）も隠しシート「アクションプランキャッシュ」に写す
  try { results.push(refreshActionPlanCache()); } catch (error) { results.push("NG アクションプラン：" + error.message); }
  const message = results.join("\n");
  console.log(message);
  return message;
}

/**
 * 【管理者が最初に1回だけ実行】1時間ごとの自動更新を設定して、すぐ1回写す。
 */
function setupAiPromptCacheTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "refreshAiPromptCache") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("refreshAiPromptCache").timeBased().everyHours(1).create();
  return refreshAiPromptCache();
}

/**
 * 種別（weekly / month。旧：next / review）の指示書の本文を返す（画面のコピーボタンから呼ばれる。10分キャッシュ付き）。
 * 2026-10-13：まず隠しシート「AI指示書キャッシュ」から読む（ドキュメントの承認がいらない）。
 * シートにまだ無いときだけ、今までどおりドキュメントを直接読む。
 */
function getAiPromptFromDoc(type) {
  const docId = AI_PROMPT_DOC_IDS[type];
  if (!docId) {
    throw new Error("プロンプト種別（" + type + "）に対応するドキュメントが見つかりません。");
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = "aiPrompt:v2:" + type;
  const cached = cache.get(cacheKey);
  if (cached) return cached;

  // ① 隠しシートから読む
  const sheet = getSS_().getSheetByName(AI_PROMPT_CACHE_SHEET);
  const rows = sheet && sheet.getLastRow() >= 2
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues()
    : [];
  let text = rows
    .filter(function(r) { return r[0] === type; })
    .sort(function(a, b) { return Number(a[1]) - Number(b[1]); })
    .map(function(r) { return String(r[4] || ""); })
    .join("");

  // ② シートに無いときだけ、今までどおりドキュメントを直接読む（承認済みの人はこれで動く）
  if (!text) {
    try {
      text = DocumentApp.openById(docId).getBody().getText().trim();
      if (!text) throw new Error("ドキュメント本文が空です。");
    } catch (error) {
      console.error("AIプロンプト読込エラー: " + error.message);
      throw new Error("AIプロンプトの読み込みに失敗しました。管理者に連絡してください。（管理者の方：refreshAiPromptCache を実行）：" + error.message);
    }
  }

  if (text.length < 90000) cache.put(cacheKey, text, 600);
  return text;
}

// ==========================================================================
// ■SECTION 15. 問い合わせ（Slack通知）
//   画面の「使い方・相談」から送られた内容を管理者へSlack通知します。メールアドレス・予定名・回答内容は送りません。
// ==========================================================================

/**
 * 週報アプリの問い合わせを管理者へSlack通知する。
 * メールアドレス・予定名・週報回答は送信しない。
 */
function sendWeeklyAppHelpRequest(payload) {
  payload = payload || {};
  const properties = PropertiesService.getScriptProperties();
  const token = String(properties.getProperty("SLACK_BOT_TOKEN") || "").trim();
  const channel = String(
    properties.getProperty("SLACK_HELP_CHANNEL_ID") ||
    properties.getProperty("SLACK_CHANNEL_ID") ||
    ""
  ).trim();
  const mentionIds = getAdminSlackMentionIds_();
  if (!token || token.indexOf("xoxb-") !== 0) {
    throw new Error("Slack通知の設定が未完了です。SLACK_BOT_TOKENを確認してください。");
  }
  if (!channel) {
    throw new Error("Slack通知先が未設定です。SLACK_HELP_CHANNEL_IDを確認してください。");
  }
  if (!mentionIds.length) {
    throw new Error("通知する管理者が未設定です。メンバー管理の「管理者通知」を確認してください。");
  }
  const allowedCategories = [
    "予定が表示されない",
    "保存・提出できない",
    "週報を修正したい",
    "SAL更新について",
    "来週の打ち手について",
    "その他"
  ];
  const category = String(payload.category || "").trim();
  const inquiry = String(payload.inquiry || "").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").trim();
  if (allowedCategories.indexOf(category) < 0) {
    throw new Error("問い合わせ種別を選択してください。");
  }
  if (!inquiry) {
    throw new Error("問い合わせ内容を入力してください。");
  }
  if (inquiry.length > 300) {
    throw new Error("問い合わせ内容は300文字以内で入力してください。");
  }
  const userContext = getCurrentUserContext_();
  const userName = escapeSlackHelpText_(String(userContext.name || "氏名未取得").slice(0, 80));
  const weekLabel = escapeSlackHelpText_(String(payload.weekLabel || "未選択").slice(0, 100));
  const dayLabel = escapeSlackHelpText_(String(payload.dayLabel || "未選択").slice(0, 60));
  const safeCategory = escapeSlackHelpText_(category);
  const safeInquiry = escapeSlackHelpText_(inquiry);
  const mentions = mentionIds.map(function(id) { return "<@" + id + ">"; }).join(" ");
  const cache = CacheService.getScriptCache();
  const rateKey = "weekly-help-" + Utilities.base64EncodeWebSafe(
    String(Session.getActiveUser().getEmail() || userName)
  ).slice(0, 80);
  if (cache.get(rateKey)) {
    throw new Error("直前に送信済みです。1分ほど待ってから再度お試しください。");
  }
  const message = [
    mentions,
    ":question: *活動ログアプリから問い合わせが届きました*",
    "*利用者*：" + userName,
    "*対象週*：" + weekLabel,
    "*選択日*：" + dayLabel,
    "*種別*：" + safeCategory,
    "*内容*：\n" + safeInquiry
  ].join("\n");
  const response = UrlFetchApp.fetch("https://slack.com/api/chat.postMessage", {
    method: "post",
    contentType: "application/json; charset=utf-8",
    headers: { Authorization: "Bearer " + token },
    payload: JSON.stringify({ channel: channel, text: message }),
    muteHttpExceptions: true
  });
  const responseCode = response.getResponseCode();
  let body = {};
  try {
    body = JSON.parse(response.getContentText() || "{}");
  } catch (error) {
    body = {};
  }
  if (responseCode < 200 || responseCode >= 300 || body.ok !== true) {
    throw new Error("Slack通知に失敗しました：" + (body.error || ("HTTP " + responseCode)));
  }
  cache.put(rateKey, "1", 60);
  return { success: true, message: "管理者へSlackで問い合わせを送りました。" };
}

/**
 * Apps Scriptエディタから実行するSlack問い合わせ通知テスト。
 */
function testWeeklyAppHelpSlackNotification() {
  return sendWeeklyAppHelpRequest({
    weekLabel: "テスト対象週",
    dayLabel: "テスト日",
    category: "その他",
    inquiry: "活動ログアプリの問い合わせ通知テストです。"
  });
}

function escapeSlackHelpText_(value) {
  return String(value || "")
    .replace(/&/g, "\&amp;")
    .replace(/</g, "\&lt;")
    .replace(/>/g, "\&gt;");
}

// ==========================================================================
// ■SECTION 16. 管理者用（手動実行）
//   画面からは呼ばれません。Apps Script エディタで関数を選んで「実行」して使います。
// ==========================================================================

function debugMemberHeaders() {
  const sheet = getSS_().getSheetByName(MEMBER_MASTER_SHEET_NAME);
  if (!sheet) { console.log("シート「" + MEMBER_MASTER_SHEET_NAME + "」が見つかりません"); return; }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(v => String(v || ""));
  console.log("1行目:", JSON.stringify(headers));
  const missing = MEMBER_MASTER_REQUIRED_HEADERS.filter(h => !headers.map(x => x.trim()).includes(h));
  console.log("不足している必須列:", JSON.stringify(missing));
  console.log("行数:", sheet.getLastRow());
}

function debugCalendarCacheDuplicates() {
  const ss = getSS_();
  Object.keys(SF_LOCATION_SHEET_BY_TEAM).concat(["konica"]).forEach(function(teamKey) {
    const sheet = ss.getSheetByName("キャッシュ_" + teamKey);
    if (!sheet || sheet.getLastRow() < 2) return;
    const rows = sheet.getDataRange().getValues();
    const seen = {};
    const dupes = [];
    for (let i = 1; i < rows.length; i++) {
      const date = toValidDate_(rows[i][0]);
      if (!date) continue;
      const key = Utilities.formatDate(date, "Asia/Tokyo", "yyyy-MM-dd") + "|" + String(rows[i][1] || "").toLowerCase();
      if (seen[key]) dupes.push(key + "（行" + (i + 1) + "）"); else seen[key] = true;
    }
    console.log("キャッシュ_" + teamKey + "：重複 " + dupes.length + "件" + (dupes.length ? "\n" + dupes.slice(0, 20).join("\n") : ""));
  });
}

// このコードのバージョン印。checkProjectSetup() の結果に表示される。更新したら日付を書き換える
// ==========================================================================
// 2026-11-17：過去の「終了理由」を BANT＋Fit にそろえる（1回だけ実行）
//   入力画面の「帯同訪問にて終了」の理由を BANT＋Fit に変えたので、保存済みの古い理由も同じ言葉に書き換える
//   （管理者アプリ・マイ週報・分析シートで、新旧の理由が混ざらないように）。
//   読み替えの表は server_analytics.gs の LOST_REASON_CATEGORY_MAP（同じ表を使う）。日程調整中→終了の理由・「その他」は変えない。
//   書き換える場所：活動報告データ_v2／活動報告データ_アーカイブ_年／SAL更新履歴 の「終了理由」、みずほ専用 の「SAL×な理由」「MPB失注理由」
//   使い方：
//     1) checkLostReasonMigration を実行 → ログに「どのシートで何件変わるか」が出る（まだ何も書き換えない）
//     2) migrateLostReasonsToBant を実行 → 書き換える。書き換える前に、各シートのコピー（バックアップ_終了理由_日時_…）を作る
//   何度実行しても同じ結果（2回目以降は 0件）。
// ==========================================================================
function lostReasonMigrationTargets_() {
  const ss = getSS_();
  const targets = [];
  const add = function(sheet, col, label) {
    if (sheet && col > 0 && sheet.getLastRow() >= 2 && sheet.getLastColumn() >= col) targets.push({ sheet: sheet, col: col, label: label });
  };
  add(ss.getSheetByName(ACTIVITY_DATA_SHEET), acCol_("lostReason"), ACTIVITY_DATA_SHEET + "「終了理由」");
  ss.getSheets().forEach(function(sheet) {
    if (sheet.getName().indexOf(ACTIVITY_ARCHIVE_SHEET_PREFIX) === 0) add(sheet, acCol_("lostReason"), sheet.getName() + "「終了理由」");
  });
  add(ss.getSheetByName(SAL_STATUS_HISTORY_SHEET), SAL_STATUS_HISTORY_HEADERS.indexOf("終了理由") + 1, SAL_STATUS_HISTORY_SHEET + "「終了理由」");
  try {   // みずほ専用（別のスプシのことがある。無ければ飛ばす。新しく作らない）
    const id = String(PropertiesService.getScriptProperties().getProperty(MIZUHO_SPREADSHEET_PROPERTY) || "").trim();
    const mzSheet = (id ? SpreadsheetApp.openById(id) : ss).getSheetByName(MIZUHO_SHEET_NAME);
    if (mzSheet) {
      add(mzSheet, MIZUHO_SHEET_HEADERS.indexOf("SAL×な理由") + 1, MIZUHO_SHEET_NAME + "「SAL×な理由」");
      add(mzSheet, MIZUHO_SHEET_HEADERS.indexOf("MPB失注理由") + 1, MIZUHO_SHEET_NAME + "「MPB失注理由」");
    }
  } catch (e) { console.log("みずほ専用シートは読めなかったので飛ばします：" + e.message); }
  return targets;
}

function lostReasonMigrationPlan_() {
  return lostReasonMigrationTargets_().map(function(t) {
    const values = t.sheet.getRange(2, t.col, t.sheet.getLastRow() - 1, 1).getValues();
    let changed = 0;
    const counts = {};
    const next = values.map(function(r) {
      const before = String(r[0] || "").trim();
      const after = LOST_REASON_CATEGORY_MAP[before];
      if (!after) return [r[0]];
      changed++;
      counts[before + " → " + after] = (counts[before + " → " + after] || 0) + 1;
      return [after];
    });
    return { target: t, values: next, changed: changed, counts: counts };
  });
}

function checkLostReasonMigration() {
  const lines = ["（確認だけ。まだ書き換えていません）"];
  lostReasonMigrationPlan_().forEach(function(p) {
    lines.push(p.target.label + "：" + p.changed + "件" + (p.changed ? "（" + Object.keys(p.counts).map(function(k) { return k + " " + p.counts[k] + "件"; }).join("／") + "）" : ""));
  });
  const text = lines.join("\n");
  console.log(text);
  return text;
}

function migrateLostReasonsToBant() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);   // 保存と同時に書き換えないよう、保存と同じ鍵を取る
  try {
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Tokyo", "yyyyMMdd_HHmm");
    const lines = [];
    const backedUp = {};
    lostReasonMigrationPlan_().forEach(function(p) {
      if (!p.changed) { lines.push(p.target.label + "：0件"); return; }
      const sheet = p.target.sheet;
      const key = sheet.getParent().getId() + "|" + sheet.getSheetId();
      if (!backedUp[key]) {   // 書き換える前に、シートごとコピーを残す（戻したいときは、このコピーから戻す）
        sheet.copyTo(sheet.getParent()).setName(("バックアップ_終了理由_" + stamp + "_" + sheet.getName()).slice(0, 99));
        backedUp[key] = true;
      }
      sheet.getRange(2, p.target.col, p.values.length, 1).setValues(p.values);   // 終了理由の列だけを書き換える
      lines.push(p.target.label + "：" + p.changed + "件を書き換えました");
    });
    SpreadsheetApp.flush();
    const text = lines.join("\n") + "\n（マイ週報・管理者アプリの表示は、数分以内に新しい理由になります）";
    console.log(text);
    return text;
  } finally {
    lock.releaseLock();
  }
}

const APP_BUILD = "2026-11-20 / 列定義65列(スキーマ5.8) / 停滞アラート7日（追客予定日つきは予定日から3日）";

/**
 * 「プロジェクトの設定が合っているか・コードが最新か」を確認する。
 * Apps Script エディタでこの関数を選んで「実行」→ 下の「実行ログ」に結果が出る（値の中身は出さない）。
 * NG と出た行を、そのまま貼って共有すれば、原因をすぐ特定できる。
 */
function checkProjectSetup() {
  const lines = [];
  const ok = function(cond, label, detail) { lines.push((cond ? "OK   " : "NG   ") + label + (detail ? " … " + detail : "")); };
  lines.push("ビルド: " + APP_BUILD);

  // 1) HTML ファイルの名前（doGet / include が、この名前で探す）
  lines.push("--- HTMLファイル（エディタ左のファイル一覧に、この名前が必要）");
  ["page_input", "page_myreport", "css_common", "js_common", "js_input", "js_myreport"].forEach(function(name) {
    try {
      // 2026-11-12：getContent() だと page_* の先頭の説明（HTMLのコメント）が消されて、最新でも「古い」と出ていた。貼った中身そのもの（getRawContent）で見る
      const content = HtmlService.createTemplateFromFile(name).getRawContent();
      // 新しい版は、先頭に「ファイル: 名前.html」という説明が付いている。無ければ古い内容のまま
      const isLatest = content.indexOf("ファイル: " + name + ".html") >= 0;
      ok(content.length > 0 && isLatest, name, isLatest
        ? "最新版（" + content.length + "文字）"
        : "古い内容のままです。出力した「" + name + ".html」の中身で丸ごと上書きしてください");
    } catch (e) {
      ok(false, name, "見つかりません。ファイル名（拡張子なし）を確認");
    }
  });
  ["index", "myreport", "styles", "common_js", "input_js", "myreport_js"].forEach(function(name) {
    try { HtmlService.createHtmlOutputFromFile(name); lines.push("注意 古い名前「" + name + "」が残っています（新しい名前で動いているなら削除してよい）"); } catch (e) { /* 無ければ正常 */ }
  });

  // 2) 関数が入っているか（コードが最新か）
  lines.push("--- 最新のコードか（新しい機能の関数があるか）");
  ok(typeof getTriggerCandidates === "function", "getTriggerCandidates", "きっかけ活動の候補");
  ok(typeof searchTriggerActivities === "function", "searchTriggerActivities", "きっかけ活動の検索");
  ok(typeof suggestSalesforceLocationsForSchedules === "function", "suggestSalesforceLocationsForSchedules", "SF拠点の候補");
  ok(typeof getSfLocationBundle === "function", "getSfLocationBundle", "SF拠点の候補データ（2026-11-06）");
  ok(typeof getSalAttention === "function", "getSalAttention", "停滞アラート");
  ok(typeof getWeeklyEntryContext === "function", "getWeeklyEntryContext", "入力ページの起動");
  ok(typeof rebuildAnalyticsSheets === "function", "rebuildAnalyticsSheets", "分析シート（server_analytics）");
  ok(typeof activityKindOf_ === "function", "activityKindOf_", "活動種別（server_main の末尾付近）");
  ok(ACTIVITY_DATA_COLUMNS.length === 65, "列定義が65列", "実際: " + ACTIVITY_DATA_COLUMNS.length + "列");
  ok(ACTIVITY_DATA_SCHEMA_VERSION === "5.8", "スキーマ 5.8", "実際: " + ACTIVITY_DATA_SCHEMA_VERSION);
  ok(typeof getMonthlyReviewData === "function", "getMonthlyReviewData", "月末の振り返り");

  // 3) スプレッドシート（読み取りだけ。何も書き換えない）
  lines.push("--- スプレッドシート");
  try {
    const ss = getSS_();
    const sheet = ss.getSheetByName(ACTIVITY_DATA_SHEET);
    if (!sheet) {
      ok(false, ACTIVITY_DATA_SHEET, "シートがありません");
    } else {
      const width = Math.min(sheet.getLastColumn(), ACTIVITY_DATA_HEADERS.length);
      const headers = sheet.getLastRow() >= 1 ? sheet.getRange(1, 1, 1, ACTIVITY_DATA_HEADERS.length).getValues()[0] : [];
      const wrong = [];
      ACTIVITY_DATA_HEADERS.forEach(function(h, i) { if (headers[i] && headers[i] !== h) wrong.push((i + 1) + "列目「" + headers[i] + "」(想定「" + h + "」)"); });
      const missing = ACTIVITY_DATA_HEADERS.filter(function(h, i) { return !headers[i]; }).length;
      ok(wrong.length === 0, ACTIVITY_DATA_SHEET + " の見出し", wrong.length ? "食い違い: " + wrong.join("、") : (missing ? "末尾の" + missing + "列は未作成（初回の保存で自動で追加される）" : "全" + width + "列そろっている"));
      ok(true, ACTIVITY_DATA_SHEET + " の行数", String(Math.max(0, sheet.getLastRow() - 1)) + "行");
    }
    [DAILY_CHECKIN_SHEET, MEMBER_MASTER_SHEET_NAME, SAL_STATUS_HISTORY_SHEET, SAL_SIM_SHEET].forEach(function(name) {
      ok(Boolean(ss.getSheetByName(name)), "シート「" + name + "」");
    });
  } catch (e) {
    ok(false, "スプレッドシートを開く", e.message);
  }

  // 4) スクリプト プロパティ（キー名が設定済みかだけ。値は表示しない）
  lines.push("--- スクリプト プロパティ（設定済みかだけ表示。値は出さない）");
  const props = PropertiesService.getScriptProperties();
  const has = function(key) { return String(props.getProperty(key) || "").trim() !== ""; };
  ok(has("SLACK_BOT_TOKEN"), "SLACK_BOT_TOKEN", has("SLACK_BOT_TOKEN") ? "設定済み" : "未設定（問い合わせのSlack通知が動きません）");
  ok(has("SLACK_HELP_CHANNEL_ID") || has("SLACK_CHANNEL_ID"), "SLACK_HELP_CHANNEL_ID または SLACK_CHANNEL_ID", "送り先チャンネル");

  // 5) トリガー
  lines.push("--- トリガー（時間で自動実行するもの）");
  const triggers = ScriptApp.getProjectTriggers();
  if (!triggers.length) lines.push("     （なし）");
  triggers.forEach(function(t) { lines.push("     " + t.getHandlerFunction() + "（" + t.getEventType() + "）"); });
  ok(triggers.some(function(t) { return t.getHandlerFunction() === "rebuildAnalyticsSheets"; }), "分析シートの自動更新", "なければ setupAnalyticsTrigger を1回実行");

  // 6) デプロイURL
  lines.push("--- Webアプリ");
  lines.push("     URL: " + (ScriptApp.getService().getUrl() || "（未デプロイ）"));
  lines.push("     ※ コードを変えたら「デプロイを管理」→ 編集 → 新しいバージョン、で再デプロイ（これをしないと画面は古いまま）");

  const text = lines.join("\n");
  console.log(text);
  return text;
}

/**
 * 2026-10-13：Googleドキュメントの権限を許可するための関数（エディタから手動で実行する）。
 * 実行すると承認画面が出るので、「すべて選択」にチェックを入れて許可する。
 * 指示書のドキュメント（AI_PROMPT_DOC_IDS）を開けるかどうかも確認する。
 */
function authorizeGoogleDocsAccess() {
  const ids = (typeof AI_PROMPT_DOC_IDS !== "undefined" && AI_PROMPT_DOC_IDS) ? AI_PROMPT_DOC_IDS : {};
  const results = [];
  Object.keys(ids).forEach(function(key) {
    const id = String(ids[key] || "").trim();
    if (!id) return;
    try {
      results.push("OK  " + key + "：" + DocumentApp.openById(id).getName());
    } catch (error) {
      results.push("NG  " + key + "：" + error.message);
    }
  });
  if (!results.length) {
    // 指示書のIDが見つからないときも、ドキュメントの権限だけは求める
    DocumentApp.getActiveDocument();
    results.push("指示書のID（AI_PROMPT_DOC_IDS）が見つからなかったため、権限の許可だけ行いました");
  }
  const message = results.join("\n");
  console.log(message);
  return message;
}
