/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを自動作成する。
 *
 * 【注意】NotebookLMの【KB】社内会議議事録へのソース追加/同期は
 * 外部から操作できるAPIが存在しないため自動化できない。
 * ドキュメントが更新・新規作成された際は、代わりに自分宛てにリマインドメールを送信する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. INITIAL_SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 5. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 初回セットアップ時の「議事録まとめ」ドキュメントID（URLの /d/ と /edit の間の文字列）。
// 2回目以降は月替わりのたびに PropertiesService に保存された最新のドキュメントIDが優先される。
const INITIAL_SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在使用中の「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
const CURRENT_DOC_ID_KEY = 'currentSummaryDocId';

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

// =========================================

/**
 * メインエントリポイント: 新しい文字起こしファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const processedIds = getProcessedIds();
  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）。月替わり判定を正しく行うために必須。
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  const touchedDocIds = new Set();
  const newlyCreatedDocIds = new Set();

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      processedIds.add(file.getId());
      continue;
    }

    const { docId, isNewDoc } = getOrCreateSummaryDocForDate(fileDate);
    if (isNewDoc) newlyCreatedDocIds.add(docId);

    const summaryDoc = DocumentApp.openById(docId);
    const body = summaryDoc.getBody();
    body.appendHorizontalRule();
    body.appendParagraph(content);
    summaryDoc.saveAndClose();

    if (fileDate) {
      updateSummaryDocTitle(docId, fileDate);
    }

    touchedDocIds.add(docId);
    processedIds.add(file.getId());
    Logger.log(`追記完了: ${file.getName()} → ${DriveApp.getFileById(docId).getName()}`);
  }

  saveProcessedIds(processedIds);
  notifyNotebookLmSyncNeeded(touchedDocIds, newlyCreatedDocIds);
  Logger.log('処理が完了しました。');
}

/**
 * 会議日に応じて使用すべき「議事録まとめ」ドキュメントIDを返す。
 * 保存されている現在のドキュメントの月と会議日の月が異なる場合は、
 * 新しいドキュメントを作成して切り替える。
 */
function getOrCreateSummaryDocForDate(fileDate) {
  const props = PropertiesService.getScriptProperties();
  let docId = props.getProperty(CURRENT_DOC_ID_KEY) || INITIAL_SUMMARY_DOC_ID;

  if (!fileDate) {
    if (!props.getProperty(CURRENT_DOC_ID_KEY)) {
      props.setProperty(CURRENT_DOC_ID_KEY, docId);
    }
    return { docId, isNewDoc: false };
  }

  const currentTitle = DriveApp.getFileById(docId).getName();
  const currentEndDate = extractCurrentLatestDate(currentTitle);
  const monthChanged = currentEndDate &&
    (fileDate.getFullYear() !== currentEndDate.getFullYear() ||
      fileDate.getMonth() !== currentEndDate.getMonth());

  if (monthChanged) {
    docId = createNewSummaryDoc(docId, fileDate);
    props.setProperty(CURRENT_DOC_ID_KEY, docId);
    return { docId, isNewDoc: true };
  }

  if (!props.getProperty(CURRENT_DOC_ID_KEY)) {
    props.setProperty(CURRENT_DOC_ID_KEY, docId);
  }
  return { docId, isNewDoc: false };
}

/**
 * 月替わり用の新しい「議事録まとめ」ドキュメントを作成する。
 * 元のドキュメントと同じフォルダに配置する。
 */
function createNewSummaryDoc(previousDocId, startDate) {
  const dateStr = formatDate(startDate);
  const title = `議事録まとめ（${dateStr}~${dateStr})`;

  const newDoc = DocumentApp.create(title);
  const newFile = DriveApp.getFileById(newDoc.getId());

  const previousFile = DriveApp.getFileById(previousDocId);
  const parents = previousFile.getParents();
  if (parents.hasNext()) {
    const parent = parents.next();
    parent.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  Logger.log(`月が変わったため新規ドキュメントを作成しました: ${title}`);
  return newDoc.getId();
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
  const newDateStr = formatDate(latestDate);

  // "~日付)" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+\)/, `~${newDateStr})`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * Date を "YYYY/MM/DD" 形式の文字列に整形する
 */
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
}

/**
 * これまでに使われた「議事録まとめ」ドキュメントIDの集合を返す
 * （月替わりで作成された過去のドキュメントも文字起こし扱いしないよう除外するため）
 */
function getKnownSummaryDocIds() {
  const props = PropertiesService.getScriptProperties();
  const ids = new Set([INITIAL_SUMMARY_DOC_ID]);
  const current = props.getProperty(CURRENT_DOC_ID_KEY);
  if (current) ids.add(current);
  return ids;
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds) {
  const results = [];
  const summaryDocIds = getKnownSummaryDocIds();

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      if (!processedIds.has(file.getId()) && !summaryDocIds.has(file.getId())) {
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
 * NotebookLMへのソース追加/同期は自動化できないため、
 * ドキュメントが更新・新規作成された旨をメールで通知する。
 */
function notifyNotebookLmSyncNeeded(touchedDocIds, newlyCreatedDocIds) {
  if (touchedDocIds.size === 0) return;

  const lines = [];
  touchedDocIds.forEach(docId => {
    const file = DriveApp.getFileById(docId);
    const label = newlyCreatedDocIds.has(docId) ? '【新規作成】' : '【更新】';
    lines.push(`${label}${file.getName()}\n${file.getUrl()}`);
  });

  const body =
    '議事録まとめドキュメントが更新されました。\n' +
    'NotebookLMの【KB】社内会議議事録への反映は自動化できないため、手動で対応してください。\n' +
    '（新規作成の場合はソースとして追加、既存ドキュメントの場合は同期してください）\n\n' +
    lines.join('\n\n');

  MailApp.sendEmail(Session.getActiveUser().getEmail(), '[議事録まとめ] NotebookLM同期が必要です', body);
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
