/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google MeetのGeminiメモがDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 5. トリガーを設定: 「時間主導型」>「時間ベースのタイマー」>「1時間おき」
 *
 * 【初回実行時の注意】
 * 最初の実行時は、ドキュメントタイトルの最新日付より後に作成されたファイルのみを
 * 処理します。過去のファイルをすべて再処理したい場合は resetProcessedIds() を実行してください。
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントのID（URLの /d/ と /edit の間の文字列）
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 検索対象のファイルタイトルパターン（部分一致）
const TRANSCRIPT_PATTERNS = [
  'Gemini によるメモ',
  'Gemini によるノート',
];

// ファイルタイトルから会議日を抽出する正規表現パターン
// 例: "ノウハウバンク社内 - 2026/05/11 10:01 JST - Gemini によるメモ"
const DATE_PATTERNS = [
  /(\d{4})\/(\d{2})\/(\d{2})/,      // 2026/05/11
  /(\d{4})-(\d{2})-(\d{2})/,        // 2026-05-11
  /(\d{4})年(\d{1,2})月(\d{1,2})日/, // 2026年5月11日
];

// =========================================

/**
 * メインエントリポイント: 新しい文字起こしファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const summaryDoc = DocumentApp.openById(SUMMARY_DOC_ID);
  const currentTitle = summaryDoc.getName();
  const currentLatestDate = extractCurrentLatestDate(currentTitle);

  Logger.log(`現在のドキュメント: ${currentTitle}`);
  Logger.log(`現在の最新会議日: ${currentLatestDate ? currentLatestDate.toLocaleDateString('ja-JP') : 'なし'}`);

  const processedIds = getProcessedIds();
  const transcriptFiles = findNewTranscriptFiles(processedIds, currentLatestDate);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    summaryDoc.saveAndClose();
    return;
  }

  Logger.log(`新しいファイル: ${transcriptFiles.length}件`);

  // 作成日時順にソート（古い順に追記）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let latestMeetingDate = currentLatestDate;
  const body = summaryDoc.getBody();

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content || content.trim() === '') {
      Logger.log(`内容なしのためスキップ: ${file.getName()}`);
      processedIds.add(file.getId());
      continue;
    }

    // 区切り線を追加
    body.appendHorizontalRule();

    // 会議名を見出しとして追加
    const headerPara = body.appendParagraph(file.getName());
    headerPara.setHeading(DocumentApp.ParagraphHeading.HEADING3);

    // 本文を行ごとに追記（改行を正しく再現するため）
    appendTextLines(body, content);

    // 処理済みとして記録
    processedIds.add(file.getId());

    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()}`);
  }

  summaryDoc.saveAndClose();

  // ファイル名を更新（最新会議日が変わった場合のみ）
  if (latestMeetingDate && (!currentLatestDate || latestMeetingDate > currentLatestDate)) {
    updateSummaryDocTitle(latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * 本文テキストを行ごとに段落として追記する
 * appendParagraph(multilineString) は改行を正しく扱わないため、行ごとに分割して追加する
 */
function appendTextLines(body, text) {
  const lines = text.split('\n');
  for (const line of lines) {
    body.appendParagraph(line);
  }
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → Date(2026, 4, 11)
 */
function extractCurrentLatestDate(title) {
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
      const year  = parseInt(match[1]);
      const month = parseInt(match[2]) - 1;
      const day   = parseInt(match[3]);
      return new Date(year, month, day);
    }
  }
  return null;
}

/**
 * 議事録まとめのタイトルを最新会議日で更新する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → "議事録まとめ（2025/5/19~2026/05/13)"
 */
function updateSummaryDocTitle(latestDate) {
  const file = DriveApp.getFileById(SUMMARY_DOC_ID);
  const currentTitle = file.getName();

  const year  = latestDate.getFullYear();
  const month = String(latestDate.getMonth() + 1).padStart(2, '0');
  const day   = String(latestDate.getDate()).padStart(2, '0');
  const newDateStr = `${year}/${month}/${day}`;

  // "~日付)" または "~日付）" の部分を置換（全角・半角の閉じ括弧両方に対応）
  const newTitle = currentTitle.replace(/~[\d/年月日-]+[)）]/, `~${newDateStr})`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  } else {
    Logger.log(`ファイル名変更なし（パターン不一致）: ${currentTitle}`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する
 * afterDate が指定された場合、その日付より後に作成されたファイルのみを対象とする
 */
function findNewTranscriptFiles(processedIds, afterDate) {
  const results = [];

  // DriveApp の createdTime フィルタ用に ISO 形式の日時文字列を作成
  // 当日を含めるため、afterDate の翌日 0:00 ではなく当日の 0:00 から検索する
  const dateFilter = afterDate
    ? ` and createdTime > '${toIsoString(afterDate)}'`
    : '';

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query =
      `title contains '${pattern}'` +
      ` and mimeType = 'application/vnd.google-apps.document'` +
      ` and trashed = false` +
      dateFilter;

    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      // 議事録まとめ自身と処理済みファイルは除外
      if (file.getId() !== SUMMARY_DOC_ID && !processedIds.has(file.getId())) {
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
 * Date を ISO 8601 形式の文字列に変換する（Drive API クエリ用）
 */
function toIsoString(date) {
  // Drive API の createdTime は UTC で比較されるため、日付の 00:00:00 JST を UTC に変換
  const jstOffsetMs = 9 * 60 * 60 * 1000;
  const midnight = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  const utcMidnight = new Date(midnight.getTime() - jstOffsetMs);
  return utcMidnight.toISOString();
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
  try {
    return new Set(JSON.parse(stored));
  } catch (_) {
    return new Set();
  }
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
