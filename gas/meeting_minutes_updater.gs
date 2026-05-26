/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）またはアップロードされた
 * テキストファイルがDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. 「実行 > checkNewMeetingTranscripts を実行」でテスト（初回は権限許可が必要）
 * 4. トリガーを設定: 「時間主導型」>「時間ベースのタイマー」>「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントのタイトルプレフィックス（動的検索に使用）
const SUMMARY_DOC_TITLE_PREFIX = '議事録まとめ（2025/5/19~';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 検索対象のファイルタイトルパターン（部分一致）
const TRANSCRIPT_PATTERNS = [
  'Gemini によるメモ',
  'Gemini によるノート',
  '文字起こし',
];

// ファイルタイトルから会議日を抽出する正規表現パターン
// 例: "ノウハウバンク社内 - 2026/05/27 10:01 JST - Gemini によるメモ"
const DATE_PATTERNS = [
  /(\d{4})\/(\d{2})\/(\d{2})/,       // 2026/05/27
  /(\d{4})-(\d{2})-(\d{2})/,         // 2026-05-27
  /(\d{4})年(\d{1,2})月(\d{1,2})日/,  // 2026年5月27日
];

// =========================================

/**
 * メインエントリポイント: 新しい文字起こしファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const summaryFile = findSummaryDocument();
  if (!summaryFile) {
    Logger.log('エラー: 議事録まとめドキュメントが見つかりませんでした。');
    return;
  }

  Logger.log(`対象ドキュメント: ${summaryFile.getName()} (${summaryFile.getId()})`);

  const processedIds = getProcessedIds();
  const transcriptFiles = findNewTranscriptFiles(processedIds, summaryFile.getId());

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  const summaryDoc = DocumentApp.openById(summaryFile.getId());
  let latestMeetingDate = extractCurrentLatestDate(summaryFile.getName());
  const body = summaryDoc.getBody();

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getFileContent(file);

    if (!content || content.trim() === '') {
      Logger.log(`内容を取得できなかったためスキップ: ${file.getName()}`);
      continue;
    }

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);

    // 処理済みとして記録
    processedIds.add(file.getId());

    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()}`);
  }

  summaryDoc.saveAndClose();

  // ファイル名を更新
  if (latestMeetingDate) {
    updateSummaryDocTitle(summaryFile, latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * タイトルプレフィックスで議事録まとめドキュメントを動的に検索する
 * 【追記済み】プレフィックスのないもので最新日付のものを返す
 */
function findSummaryDocument() {
  const query = `title contains '${SUMMARY_DOC_TITLE_PREFIX}' and mimeType = 'application/vnd.google-apps.document'`;
  const files = DriveApp.searchFiles(query);

  let latestFile = null;
  let latestDate = null;

  while (files.hasNext()) {
    const file = files.next();
    const name = file.getName();
    // 【追記済み】プレフィックスのついたファイルはスキップ
    if (name.startsWith('【追記済み】')) continue;

    const date = extractCurrentLatestDate(name);
    if (!latestDate || (date && date > latestDate)) {
      latestDate = date;
      latestFile = file;
    }
  }

  return latestFile;
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/18）" → Date(2026,4,18)
 */
function extractCurrentLatestDate(title) {
  const match = title.match(/~(\d{4})\/(\d{2})\/(\d{2})[)）]/);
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
 * 例: "議事録まとめ（2025/5/19~2026/05/18）" → "議事録まとめ（2025/5/19~2026/05/27）"
 * 半角・全角どちらの閉じ括弧にも対応
 */
function updateSummaryDocTitle(summaryFile, latestDate) {
  const currentTitle = summaryFile.getName();

  const year = latestDate.getFullYear();
  const month = String(latestDate.getMonth() + 1).padStart(2, '0');
  const day = String(latestDate.getDate()).padStart(2, '0');
  const newDateStr = `${year}/${month}/${day}`;

  // "~日付)" または "~日付）" の部分を置換（半角・全角両対応）
  const newTitle = currentTitle.replace(/~[\d/年月日-]+[)）]/, `~${newDateStr}）`);

  if (newTitle !== currentTitle) {
    summaryFile.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  } else {
    Logger.log(`ファイル名変更なし（既に最新）: "${currentTitle}"`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する（Google Doc およびテキストファイル対応）
 */
function findNewTranscriptFiles(processedIds, summaryDocId) {
  const results = [];
  const seen = new Set();

  for (const pattern of TRANSCRIPT_PATTERNS) {
    // Google Docs を検索
    const docQuery = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    collectFiles_(DriveApp.searchFiles(docQuery), processedIds, summaryDocId, results, seen);

    // テキストファイルを検索
    const txtQuery = `title contains '${pattern}' and mimeType = 'text/plain'`;
    collectFiles_(DriveApp.searchFiles(txtQuery), processedIds, summaryDocId, results, seen);
  }

  return results;
}

/**
 * ファイルイテレータから未処理のものだけを収集する（内部ヘルパー）
 */
function collectFiles_(iterator, processedIds, excludeId, results, seen) {
  while (iterator.hasNext()) {
    const file = iterator.next();
    const id = file.getId();
    if (!seen.has(id) && !processedIds.has(id) && id !== excludeId) {
      results.push(file);
      seen.add(id);
    }
  }
}

/**
 * ファイルの種類に応じてプレーンテキストを取得する
 * Google Doc の場合は DocumentApp、テキストファイルの場合は Blob を使用
 */
function getFileContent(file) {
  try {
    const mimeType = file.getMimeType();
    if (mimeType === 'application/vnd.google-apps.document') {
      const doc = DocumentApp.openById(file.getId());
      return doc.getBody().getText();
    } else {
      return file.getBlob().getDataAsString('UTF-8');
    }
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
