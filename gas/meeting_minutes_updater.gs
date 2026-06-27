/**
 * 会議文字起こし自動まとめスクリプト
 *
 * 【機能】
 * - Gemini メモ等の文字起こしファイルが Drive に追加されたとき、
 *   「議事録まとめ」ドキュメントの末尾に内容を追記してファイル名を更新する
 * - 月が変わったら新規の「議事録まとめ」ドキュメントを自動作成する
 * - 更新後に NotebookLM への追加を促すメール通知を送信する
 *   （NotebookLM には API がないため、追加手順は手動）
 *
 * 【セットアップ手順】
 * 1. script.google.com で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. INITIAL_SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. setupTrigger() を一度実行してトリガーを登録する
 */

// ========== 設定 ==========

// 初期「議事録まとめ」ドキュメントの ID（URLの /d/ と /edit の間の文字列）
const INITIAL_SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// NotebookLM 更新リマインダーメールを送信するか（true / false）
const SEND_NOTIFICATION_EMAIL = true;

// NotebookLM のノートブック名（メール本文に記載）
const NOTEBOOKLM_NOTEBOOK_NAME = '【KB】社内会議議事録';

// 検索対象の文字起こしファイルタイトルパターン（部分一致）
const TRANSCRIPT_PATTERNS = [
  'Gemini によるメモ',
  'Gemini によるノート',
  '文字起こし',
];

// ファイルタイトルから日付を抽出する正規表現パターン
const DATE_PATTERNS = [
  /(\d{4})\/(\d{2})\/(\d{2})/,       // 2026/05/11
  /(\d{4})-(\d{2})-(\d{2})/,         // 2026-05-11
  /(\d{4})年(\d{1,2})月(\d{1,2})日/,  // 2026年5月11日
  /(\d{4})\/(\d{1,2})\/(\d{1,2})/,   // 2026/5/11（ゼロ埋めなし）
];

// PropertiesService のキー
const PROCESSED_KEY = 'processedTranscriptIds';
const SUMMARY_DOC_KEY = 'currentSummaryDocId';

// =========================================

/**
 * メインエントリポイント: 新しい文字起こしファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const processedIds = getProcessedIds();
  const currentSummaryDocId = getCurrentSummaryDocId();
  const transcriptFiles = findNewTranscriptFiles(processedIds, currentSummaryDocId);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let activeSummaryDocId = currentSummaryDocId;
  let summaryFile = DriveApp.getFileById(activeSummaryDocId);
  let summaryDoc = DocumentApp.openById(activeSummaryDocId);
  let latestMeetingDate = extractLatestDateFromTitle(summaryFile.getName());
  let updatedDocIds = new Set([activeSummaryDocId]);

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName()) || new Date(file.getDateCreated());

    // 月が変わったか確認
    if (latestMeetingDate && isNewMonth(latestMeetingDate, fileDate)) {
      summaryDoc.saveAndClose();
      Logger.log(`月が変わりました (${formatDate(latestMeetingDate)} → ${formatDate(fileDate)})。新しい議事録まとめを作成します。`);

      const result = createNewSummaryDocument(summaryFile, fileDate);
      activeSummaryDocId = result.docId;
      summaryFile = result.file;
      summaryDoc = result.doc;
      latestMeetingDate = null;

      setCurrentSummaryDocId(activeSummaryDocId);
      updatedDocIds.add(activeSummaryDocId);
    }

    const content = getDocumentContent(file);
    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      processedIds.add(file.getId());
      continue;
    }

    // 末尾に区切り線と内容を追記
    const body = summaryDoc.getBody();
    appendContentToBody(body, content, fileDate);

    processedIds.add(file.getId());

    if (!latestMeetingDate || fileDate > latestMeetingDate) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()}`);
  }

  summaryDoc.saveAndClose();

  // ファイル名を最新会議日で更新
  if (latestMeetingDate) {
    updateSummaryDocTitle(activeSummaryDocId, summaryFile, latestMeetingDate);
    summaryFile = DriveApp.getFileById(activeSummaryDocId); // リネーム後に再取得
  }

  saveProcessedIds(processedIds);

  // NotebookLM 更新リマインダーを送信
  if (SEND_NOTIFICATION_EMAIL) {
    sendNotebookLMReminder(summaryFile.getName(), activeSummaryDocId);
  }

  Logger.log('処理が完了しました。');
}

// ========== ドキュメント操作 ==========

/**
 * 月変わり時に新しい議事録まとめドキュメントを作成する
 */
function createNewSummaryDocument(currentSummaryFile, startDate) {
  const dateStr = formatDate(startDate);
  const newTitle = `議事録まとめ（${dateStr}~${dateStr}）`;
  const newDoc = DocumentApp.create(newTitle);
  const newDocId = newDoc.getId();
  const newFile = DriveApp.getFileById(newDocId);

  // 元のドキュメントと同じフォルダに移動
  const parents = currentSummaryFile.getParents();
  if (parents.hasNext()) {
    const targetFolder = parents.next();
    targetFolder.addFile(newFile);
    // My Drive のルートから除去（ルートに追加されている場合のみ）
    try {
      DriveApp.getRootFolder().removeFile(newFile);
    } catch (e) {
      // ルートにない場合は無視
    }
  }

  Logger.log(`新しい議事録まとめを作成: "${newTitle}"`);
  return { docId: newDocId, file: newFile, doc: newDoc };
}

/**
 * ドキュメントの本文末尾に区切りと文字起こし内容を追記する
 */
function appendContentToBody(body, content, fileDate) {
  body.appendHorizontalRule();
  body.appendParagraph(content);
}

/**
 * 議事録まとめのファイル名を最新会議日で更新する
 */
function updateSummaryDocTitle(docId, summaryFile, latestDate) {
  const currentTitle = summaryFile.getName();
  const newDateStr = formatDate(latestDate);

  // "~日付）" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+）/, `~${newDateStr}）`);

  if (newTitle !== currentTitle) {
    summaryFile.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * Google ドキュメントのプレーンテキストを取得する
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

// ========== ファイル検索 ==========

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds, currentSummaryDocId) {
  const results = [];
  const seen = new Set();

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      const fileId = file.getId();

      if (seen.has(fileId)) continue;
      if (processedIds.has(fileId)) continue;
      if (fileId === currentSummaryDocId) continue;
      if (fileId === INITIAL_SUMMARY_DOC_ID) continue;

      seen.add(fileId);
      results.push(file);
    }
  }

  return results;
}

// ========== 日付ユーティリティ ==========

/**
 * ファイルタイトルから最新会議日（~以降の日付）を取得する
 */
function extractLatestDateFromTitle(title) {
  const match = title.match(/~(\d{4})\/(\d{1,2})\/(\d{1,2})/);
  if (match) {
    return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
  }
  // ~日付がない場合は開始日を使用
  const startMatch = title.match(/（(\d{4})\/(\d{1,2})\/(\d{1,2})/);
  if (startMatch) {
    return new Date(parseInt(startMatch[1]), parseInt(startMatch[2]) - 1, parseInt(startMatch[3]));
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
      return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
    }
  }
  return null;
}

/**
 * 2つの日付が異なる月かどうか判定する
 */
function isNewMonth(date1, date2) {
  return date1.getFullYear() !== date2.getFullYear() ||
    date1.getMonth() !== date2.getMonth();
}

/**
 * 日付を YYYY/MM/DD 形式にフォーマットする
 */
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
}

// ========== 通知 ==========

/**
 * NotebookLM への手動追加を促すメール通知を送信する
 * NotebookLM には公開 API がないため、追加操作は手動で行う必要がある
 */
function sendNotebookLMReminder(docTitle, docId) {
  try {
    const email = Session.getActiveUser().getEmail();
    const docUrl = `https://docs.google.com/document/d/${docId}/edit`;
    const subject = `【要作業】NotebookLM 更新: ${docTitle}`;
    const body =
      `議事録まとめが更新されました。\n\n` +
      `ドキュメント名: ${docTitle}\n` +
      `URL: ${docUrl}\n\n` +
      `━━ 次の手順（手動） ━━\n` +
      `NotebookLM を開き、「${NOTEBOOKLM_NOTEBOOK_NAME}」のノートブックに\n` +
      `上記ドキュメントをソースとして追加してください。\n\n` +
      `※ NotebookLM に API がないため、この手順は自動化できません。`;

    GmailApp.sendEmail(email, subject, body);
    Logger.log(`NotebookLM 更新リマインダーを ${email} に送信しました。`);
  } catch (e) {
    Logger.log(`メール送信エラー: ${e.message}`);
  }
}

// ========== PropertiesService ==========

function getCurrentSummaryDocId() {
  const stored = PropertiesService.getScriptProperties().getProperty(SUMMARY_DOC_KEY);
  return stored || INITIAL_SUMMARY_DOC_ID;
}

function setCurrentSummaryDocId(id) {
  PropertiesService.getScriptProperties().setProperty(SUMMARY_DOC_KEY, id);
}

function getProcessedIds() {
  const stored = PropertiesService.getScriptProperties().getProperty(PROCESSED_KEY);
  return stored ? new Set(JSON.parse(stored)) : new Set();
}

function saveProcessedIds(idSet) {
  PropertiesService.getScriptProperties().setProperty(PROCESSED_KEY, JSON.stringify([...idSet]));
}

// ========== セットアップ・ユーティリティ ==========

/**
 * トリガーを設定する（初回セットアップ時に一度だけ実行する）
 */
function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'checkNewMeetingTranscripts') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('checkNewMeetingTranscripts')
    .timeBased()
    .everyHours(1)
    .create();

  Logger.log('トリガーを設定しました: 1時間ごとに checkNewMeetingTranscripts を実行します。');
}

/**
 * 処理済み記録をリセットする（再処理が必要な場合に使用）
 */
function resetProcessedIds() {
  PropertiesService.getScriptProperties().deleteProperty(PROCESSED_KEY);
  Logger.log('処理済みIDをリセットしました。');
}

/**
 * 現在の設定を確認する（デバッグ用）
 */
function checkCurrentSettings() {
  const currentDocId = getCurrentSummaryDocId();
  const processedIds = getProcessedIds();
  const currentFile = DriveApp.getFileById(currentDocId);

  Logger.log(`現在の議事録まとめ: "${currentFile.getName()}" (ID: ${currentDocId})`);
  Logger.log(`処理済みファイル数: ${processedIds.size}`);
}
