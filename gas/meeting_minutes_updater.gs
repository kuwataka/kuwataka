/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わった場合は新しい「議事録まとめ」を自動作成する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_FOLDER_ID を「議事録まとめ」を保存するフォルダのIDに変更する
 * 4. initializeSummaryDoc() を一度実行して既存ドキュメントを登録する
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. トリガーを設定: 「時間主導型」>「時間ベースのタイマー」>「1時間おき」
 *
 * 【NotebookLM連携について】
 * NotebookLMには公開APIがないため、以下の手順を手動で行ってください:
 * 1. 議事録まとめが更新されたらNotebookLMを開く
 * 2. 【KB】社内会議議事録 の「ソース」>「追加」>「Googleドライブ」
 * 3. 更新された「議事録まとめ」ファイルを選択して追加
 */

// ========== 設定 ==========

// 「議事録まとめ」を保存するGoogleドライブのフォルダID
// (フォルダのURLの /folders/ 以降の文字列)
const SUMMARY_FOLDER_ID = 'YOUR_FOLDER_ID_HERE';

// 処理済みファイルIDを記録するキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在アクティブな議事録まとめドキュメントIDを記録するキー
const ACTIVE_DOC_KEY = 'activeSummaryDocId';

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
 * 【初回セットアップ用】既存の「議事録まとめ」ドキュメントをアクティブとして登録する
 * 既存ドキュメントがある場合は、このファイルIDを引数に渡して一度だけ実行する
 * 例: initializeSummaryDoc('1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE')
 */
function initializeSummaryDoc(existingDocId) {
  const docId = existingDocId || '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';
  const props = PropertiesService.getScriptProperties();
  props.setProperty(ACTIVE_DOC_KEY, docId);
  Logger.log(`アクティブドキュメントを設定しました: ${docId}`);
  Logger.log(`ドキュメント名: ${DriveApp.getFileById(docId).getName()}`);
}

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

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      processedIds.add(file.getId());
      continue;
    }

    // 月変わりチェック → 必要なら新規ドキュメント作成
    const summaryDocId = getOrCreateSummaryDoc(fileDate);
    const summaryDoc = DocumentApp.openById(summaryDocId);
    const body = summaryDoc.getBody();

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);
    summaryDoc.saveAndClose();

    // ファイル名を最新会議日で更新
    if (fileDate) {
      updateSummaryDocTitle(summaryDocId, fileDate);
    }

    processedIds.add(file.getId());
    Logger.log(`追記完了: ${file.getName()} → ${DriveApp.getFileById(summaryDocId).getName()}`);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * 会議日に対応するアクティブな議事録まとめドキュメントIDを返す
 * 月が変わっていたら新規ドキュメントを作成してそのIDを返す
 */
function getOrCreateSummaryDoc(meetingDate) {
  const props = PropertiesService.getScriptProperties();
  const activeDocId = props.getProperty(ACTIVE_DOC_KEY);

  // アクティブドキュメントが存在しない場合は新規作成
  if (!activeDocId) {
    return createNewSummaryDoc(meetingDate);
  }

  // アクティブドキュメントのタイトルから現在の月を確認
  const activeFile = DriveApp.getFileById(activeDocId);
  const latestDate = extractCurrentLatestDate(activeFile.getName());

  // 会議日が月をまたぐ場合は新規作成
  if (meetingDate && latestDate && isDifferentMonth(meetingDate, latestDate)) {
    Logger.log(`月が変わりました (${formatDate(latestDate)} → ${formatDate(meetingDate)})。新規ドキュメントを作成します。`);
    return createNewSummaryDoc(meetingDate);
  }

  return activeDocId;
}

/**
 * 新しい月用の「議事録まとめ」ドキュメントを作成する
 * タイトル例: 議事録まとめ（2026/06/01~2026/06/01）
 */
function createNewSummaryDoc(startDate) {
  const dateStr = startDate ? formatDate(startDate) : formatDate(new Date());
  const title = `議事録まとめ（${dateStr}~${dateStr}）`;

  // Google Docを新規作成
  const doc = DocumentApp.create(title);
  const docId = doc.getId();
  doc.saveAndClose();

  // 指定フォルダへ移動
  const file = DriveApp.getFileById(docId);
  if (SUMMARY_FOLDER_ID && SUMMARY_FOLDER_ID !== 'YOUR_FOLDER_ID_HERE') {
    const folder = DriveApp.getFolderById(SUMMARY_FOLDER_ID);
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
  }

  // アクティブドキュメントとして登録
  const props = PropertiesService.getScriptProperties();
  props.setProperty(ACTIVE_DOC_KEY, docId);

  Logger.log(`新規ドキュメントを作成しました: "${title}" (ID: ${docId})`);
  return docId;
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → Date(2026,4,11)
 */
function extractCurrentLatestDate(title) {
  const match = title.match(/~(\d{4})\/(\d{2})\/(\d{2})/);
  if (match) {
    return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
  }
  return null;
}

/**
 * 議事録まとめのタイトルの最新会議日部分を更新する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → "議事録まとめ（2025/5/19~2026/06/01）"
 */
function updateSummaryDocTitle(docId, latestDate) {
  const file = DriveApp.getFileById(docId);
  const currentTitle = file.getName();
  const newDateStr = formatDate(latestDate);

  // "~日付）" の部分を置換（全角括弧対応）
  const newTitle = currentTitle.replace(/~[\d/年月日-]+[）)]/,`~${newDateStr}）`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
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
 * 2つの日付が異なる月かどうか判定する
 */
function isDifferentMonth(date1, date2) {
  return date1.getFullYear() !== date2.getFullYear() ||
         date1.getMonth() !== date2.getMonth();
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds) {
  const results = [];
  const activeDocId = PropertiesService.getScriptProperties().getProperty(ACTIVE_DOC_KEY) || '';

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document' and trashed = false`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      // 自分自身（議事録まとめ）と処理済みは除外
      if (!processedIds.has(file.getId()) && file.getId() !== activeDocId) {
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
 * 日付を YYYY/MM/DD 形式にフォーマットする
 */
function formatDate(date) {
  if (!date) return '';
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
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
 * 時間ベースのトリガーをセットアップする（初回一度だけ実行）
 */
function setupTrigger() {
  // 既存トリガーを削除
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  // 1時間ごとに実行
  ScriptApp.newTrigger('checkNewMeetingTranscripts')
    .timeBased()
    .everyHours(1)
    .create();

  Logger.log('トリガーを設定しました（1時間ごと）');
}
