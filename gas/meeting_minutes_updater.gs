/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 5. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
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
  '文字起こし',
];

// ファイルタイトルから会議日を抽出する正規表現パターン
// 例: "ノウハウバンク社内 - 2026/05/11 10:01 JST - Gemini によるメモ"
const DATE_PATTERNS = [
  /(\d{4})\/(\d{1,2})\/(\d{1,2})/,       // 2026/05/11 or 2026/5/11
  /(\d{4})-(\d{1,2})-(\d{1,2})/,         // 2026-05-11 or 2026-5-11
  /(\d{4})年(\d{1,2})月(\d{1,2})日/,     // 2026年5月11日
];

// =========================================

/**
 * メインエントリポイント: 新しい文字起こしファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const processedIds = getProcessedIds();
  const summaryDoc = DocumentApp.openById(SUMMARY_DOC_ID);
  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  const body = summaryDoc.getBody();

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());

    appendTranscriptToDoc(body, file, fileDate);

    processedIds.add(file.getId());

    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()}`);
  }

  summaryDoc.saveAndClose();

  // ファイル名を更新
  if (latestMeetingDate) {
    updateSummaryDocTitle(latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * 文字起こし内容をドキュメント末尾に追記する
 * テキストを行単位で追加してフォーマットを保持する
 */
function appendTranscriptToDoc(body, file, fileDate) {
  // 区切り線
  body.appendHorizontalRule();

  // ヘッダー（会議日 + ソースファイル名）
  const dateLabel = fileDate ? formatDate(fileDate) : '日付不明';
  const header = body.appendParagraph(`【会議: ${dateLabel}】${file.getName()}`);
  header.setHeading(DocumentApp.ParagraphHeading.HEADING3);

  // 内容をテキストとして取得して行単位で追加
  const content = getDocumentText(file);
  if (!content) {
    body.appendParagraph('（内容を取得できませんでした）');
    return;
  }

  const lines = content.split('\n');
  for (const line of lines) {
    body.appendParagraph(line);
  }
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → Date(2026,4,11)
 * 全角括弧 ）と半角括弧 ) の両方に対応
 */
function extractCurrentLatestDate(title) {
  const match = title.match(/~(\d{4})\/(\d{1,2})\/(\d{1,2})[）)]/);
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
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → "議事録まとめ（2025/5/19~2026/05/18）"
 * 全角括弧 ）と半角括弧 ) の両方に対応
 */
function updateSummaryDocTitle(latestDate) {
  const file = DriveApp.getFileById(SUMMARY_DOC_ID);
  const currentTitle = file.getName();

  const newDateStr = formatDate(latestDate);

  // "~日付）" または "~日付)" の部分を置換（全角・半角両対応）
  const newTitle = currentTitle.replace(/~[\d/年月日-]+([）)])/, `~${newDateStr}$1`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  } else {
    Logger.log(`ファイル名は変更不要 (パターン不一致): "${currentTitle}"`);
  }
}

/**
 * Dateオブジェクトを "YYYY/MM/DD" 形式の文字列に変換する
 */
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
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
      if (!processedIds.has(file.getId()) && file.getId() !== SUMMARY_DOC_ID) {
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
 * Google DocumentファイルからプレーンテキストのBodyを取得する
 */
function getDocumentText(file) {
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
