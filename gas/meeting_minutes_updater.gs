/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを自動作成する。
 * 更新後はNotebookLMの【KB】社内会議議事録ノートブックへの反映を行う（後述の注意点あり）。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 5. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 *
 * 【NotebookLM連携についての注意】
 * 無料版NotebookLM (notebooklm.google.com) には、ソースを追加するための
 * 公式APIが存在しない（2026年7月時点）。Googleが公開しているAPIは
 * 別製品の「NotebookLM Enterprise」（Google Cloudのプロジェクトと
 * ライセンスが必要）向けのものであり、通常のNotebookLMには使えない。
 * そのため本スクリプトでは:
 *   - NotebookLM Enterpriseを利用している場合のみ USE_NOTEBOOKLM_ENTERPRISE_API を
 *     true にし、NOTEBOOKLM_ENTERPRISE_CONFIG を設定することで自動反映を試みる
 *     （その場合 appsscript.json の oauthScopes に
 *     "https://www.googleapis.com/auth/cloud-platform" の追加が必要）。
 *   - それ以外（無料版NotebookLMを使っている場合）はデフォルトのまま（false）にし、
 *     更新があったドキュメントへのリンクをメール通知するので、手動でNotebookLMの
 *     ソースを再アップロード（同期）してほしい。
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月が変わって新しいドキュメントが作られた後は、実際に更新対象となる
// ドキュメントIDはPropertiesServiceで管理される（ACTIVE_DOC_KEY参照）。
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 「議事録まとめ」ドキュメントのタイトルに共通する接頭辞
// （文字起こしファイルの誤検出を防ぐためにも使用する）
const SUMMARY_DOC_TITLE_PREFIX = '議事録まとめ';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在アクティブな「議事録まとめ」ドキュメントIDを記録するキー
const ACTIVE_DOC_KEY = 'activeSummaryDocId';

// アクティブなドキュメントが対象としている年月（YYYY-MM）を記録するキー
const ACTIVE_MONTH_KEY = 'activeSummaryDocMonth';

// 検索対象のファイルタイトルパターン（部分一致）
const TRANSCRIPT_PATTERNS = [
  'Gemini によるメモ',
  'Gemini によるノート',
  '文字起こし',
];

// ファイルタイトルから会議日を抽出する正規表現パターン
// 例: "ノウハウバンク社内 - 2026/05/11 10:01 JST - Gemini によるメモ"
const DATE_PATTERNS = [
  /(\d{4})\/(\d{2})\/(\d{2})/,       // 2026/05/11
  /(\d{4})-(\d{2})-(\d{2})/,         // 2026-05-11
  /(\d{4})年(\d{1,2})月(\d{1,2})日/,  // 2026年5月11日
];

// ========== NotebookLM連携設定 ==========

// true にすると、更新をNotebookLM Enterprise APIで自動反映しようとする。
// 無料版NotebookLMを使っている場合は false のままにすること（公式APIが無いため）。
const USE_NOTEBOOKLM_ENTERPRISE_API = false;

// NotebookLM Enterprise API用の設定（USE_NOTEBOOKLM_ENTERPRISE_API = true の場合のみ使用）
// 参考: NotebookLM Enterprise の "Add and manage data sources" ドキュメント
const NOTEBOOKLM_ENTERPRISE_CONFIG = {
  projectId: 'YOUR_GCP_PROJECT_ID',
  location: 'YOUR_LOCATION', // 例: 'us'
  notebookId: 'YOUR_NOTEBOOK_ID', // 【KB】社内会議議事録 ノートブックのID
};

// 自動反映できない場合（無料版NotebookLM利用時）に更新を知らせるメール送信先
const NOTIFY_EMAIL = Session.getActiveUser().getEmail();

// =========================================

/**
 * メインエントリポイント: 新しい文字起こしファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const processedIds = getProcessedIds();

  let activeDocId = getActiveSummaryDocId();
  let summaryDoc = DocumentApp.openById(activeDocId);
  let activeMonthKey = getActiveMonthKey(activeDocId, summaryDoc.getName());

  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  let body = summaryDoc.getBody();
  const updatedDocIds = new Set([activeDocId]);

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName()) || file.getDateCreated();
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    const fileMonthKey = formatMonthKey(fileDate);

    // 月が変わった場合は今のドキュメントを確定させ、新しいドキュメントを作成する
    if (fileMonthKey !== activeMonthKey) {
      summaryDoc.saveAndClose();
      if (latestMeetingDate) {
        updateSummaryDocTitle(activeDocId, latestMeetingDate);
      }

      activeDocId = createNewMonthSummaryDoc(fileDate, activeDocId);
      activeMonthKey = fileMonthKey;
      setActiveSummaryDocId(activeDocId);
      setActiveMonthKey(activeMonthKey);
      updatedDocIds.add(activeDocId);

      summaryDoc = DocumentApp.openById(activeDocId);
      body = summaryDoc.getBody();
      latestMeetingDate = fileDate;

      Logger.log(`月が変わったため新しい議事録まとめを作成しました: ${summaryDoc.getName()} (${activeDocId})`);
    }

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);

    // 処理済みとして記録
    processedIds.add(file.getId());

    if (!latestMeetingDate || fileDate > latestMeetingDate) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()}`);
  }

  summaryDoc.saveAndClose();

  // ファイル名を更新
  if (latestMeetingDate) {
    updateSummaryDocTitle(activeDocId, latestMeetingDate);
  }

  saveProcessedIds(processedIds);

  syncToNotebookLm([...updatedDocIds]);

  Logger.log('処理が完了しました。');
}

/**
 * 現在アクティブな「議事録まとめ」ドキュメントIDを取得する
 * （未設定の場合は初期値 SUMMARY_DOC_ID を使う）
 */
function getActiveSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(ACTIVE_DOC_KEY) || SUMMARY_DOC_ID;
}

function setActiveSummaryDocId(docId) {
  PropertiesService.getScriptProperties().setProperty(ACTIVE_DOC_KEY, docId);
}

/**
 * アクティブなドキュメントが対象としている年月（YYYY-MM）を取得する
 * 未設定の場合は、ドキュメントタイトルの最新会議日、それも無ければ現在日から算出する
 */
function getActiveMonthKey(docId, docTitle) {
  const props = PropertiesService.getScriptProperties();
  const stored = props.getProperty(ACTIVE_MONTH_KEY);
  if (stored) return stored;

  const latest = extractCurrentLatestDate(docTitle);
  const monthKey = formatMonthKey(latest || new Date());
  props.setProperty(ACTIVE_MONTH_KEY, monthKey);
  return monthKey;
}

function setActiveMonthKey(monthKey) {
  PropertiesService.getScriptProperties().setProperty(ACTIVE_MONTH_KEY, monthKey);
}

function formatMonthKey(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
}

function formatDateSlash(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
}

/**
 * 月が変わったときに新しい「議事録まとめ」ドキュメントを作成する
 * タイトル例: "議事録まとめ（2026/06/01~2026/06/01）"
 * 元のドキュメントと同じフォルダに作成する
 */
function createNewMonthSummaryDoc(startDate, previousDocId) {
  const dateStr = formatDateSlash(startDate);
  const title = `${SUMMARY_DOC_TITLE_PREFIX}（${dateStr}~${dateStr}）`;

  const newDoc = DocumentApp.create(title);
  const newDocId = newDoc.getId();

  const folder = getParentFolder(previousDocId);
  if (folder) {
    const file = DriveApp.getFileById(newDocId);
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
  }

  return newDocId;
}

function getParentFolder(fileId) {
  const parents = DriveApp.getFileById(fileId).getParents();
  return parents.hasNext() ? parents.next() : null;
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → Date(2026,4,11)
 */
function extractCurrentLatestDate(title) {
  // 末尾の日付部分を抽出: ~YYYY/MM/DD) のパターン
  const match = title.match(/~(\d{4})\/(\d{2})\/(\d{2})/);
  if (match) {
    return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
  }
  return null;
}

/**
 * ファイルタイトルから会議日を抽出する
 */
function extractDateFromTitle(title) {
  for (const pattern of DATE_PATTERNS) {
    const match = title.match(pattern);
    if (match) {
      const year = parseInt(match[1]);
      const month = parseInt(match[2]) - 1;
      const day = parseInt(match[3]);
      return new Date(year, month, day);
    }
  }
  return null;
}

/**
 * 議事録まとめのタイトルを最新会議日で更新する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → "議事録まとめ（2025/5/19~2026/05/18)"
 */
function updateSummaryDocTitle(docId, latestDate) {
  const file = DriveApp.getFileById(docId);
  const currentTitle = file.getName();
  const newDateStr = formatDateSlash(latestDate);

  // "~日付)" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+\)/, `~${newDateStr})`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds) {
  const results = [];

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      const isSummaryDoc = file.getName().indexOf(SUMMARY_DOC_TITLE_PREFIX) === 0;
      if (!processedIds.has(file.getId()) && !isSummaryDoc) {
        results.push(file);
      }
    }
  }

  // 重複を除去
  const seen = new Set();
  return results.filter(f => {
    if (seen.has(f.getId())) return false;
    seen.add(f.getId());
    return true;
  });
}

/**
 * Google DocumentファイルからプレーンテキストでBodyを取得する
 */
function getDocumentContent(file) {
  try {
    const doc = DocumentApp.openById(file.getId());
    return doc.getBody().getText();
  } catch (e) {
    Logger.log(`ファイル読み取りエラー (${file.getName()}): ${e.message}`);
    return null;
  }
}

/**
 * 処理済みファイルIDのSetをPropertiesServiceから読み込む
 */
function getProcessedIds() {
  const props = PropertiesService.getScriptProperties();
  const stored = props.getProperty(PROCESSED_KEY);
  if (!stored) return new Set();
  return new Set(JSON.parse(stored));
}

/**
 * 処理済みファイルIDのSetをPropertiesServiceに保存する
 */
function saveProcessedIds(idSet) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(PROCESSED_KEY, JSON.stringify([...idSet]));
}

/**
 * 処理済み記録をリセットする（再処理が必要な場合に使用）
 */
function resetProcessedIds() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROCESSED_KEY);
  Logger.log('処理済みIDをリセットしました。');
}

/**
 * 更新された「議事録まとめ」ドキュメントをNotebookLMに反映する
 */
function syncToNotebookLm(docIds) {
  if (docIds.length === 0) return;

  if (USE_NOTEBOOKLM_ENTERPRISE_API) {
    docIds.forEach(addOrRefreshNotebookLmSource);
  } else {
    notifyManualNotebookLmUpdate(docIds);
  }
}

/**
 * NotebookLM Enterprise APIを使ってソースを追加/更新する
 * （NotebookLM Enterpriseを契約している場合のみ有効。無料版NotebookLMには使えない）
 */
function addOrRefreshNotebookLmSource(docId) {
  const { projectId, location, notebookId } = NOTEBOOKLM_ENTERPRISE_CONFIG;
  const doc = DocumentApp.openById(docId);

  const url = `https://discoveryengine.googleapis.com/v1alpha/projects/${projectId}/locations/${location}/notebooks/${notebookId}/sources`;
  const payload = {
    userContent: {
      textContent: {
        content: doc.getBody().getText(),
        title: doc.getName(),
      },
    },
  };

  try {
    const response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true,
    });
    Logger.log(`NotebookLMソース追加レスポンス (${docId}): ${response.getResponseCode()} ${response.getContentText()}`);
  } catch (e) {
    Logger.log(`NotebookLMソース追加エラー (${docId}): ${e.message}`);
  }
}

/**
 * 無料版NotebookLMには自動追加APIが無いため、手動更新を促すメールを送る
 */
function notifyManualNotebookLmUpdate(docIds) {
  if (!NOTIFY_EMAIL) return;

  const links = docIds
    .map(id => `・${DriveApp.getFileById(id).getName()}\n  https://docs.google.com/document/d/${id}/edit`)
    .join('\n\n');

  const subject = '【要対応】議事録まとめの更新をNotebookLMに反映してください';
  const body =
    '以下の「議事録まとめ」ドキュメントが更新されました。\n' +
    '無料版NotebookLMにはソースを自動追加する公式APIが無いため、' +
    'お手数ですが【KB】社内会議議事録ノートブックのソースを手動で更新（再アップロード）してください。\n\n' +
    `${links}`;

  MailApp.sendEmail(NOTIFY_EMAIL, subject, body);
  Logger.log('NotebookLM手動更新の通知メールを送信しました。');
}
