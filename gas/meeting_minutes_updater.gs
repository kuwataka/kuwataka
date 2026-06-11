/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）またはテキストファイルがDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. TRANSCRIPT_FOLDER_ID を文字起こしファイルが置かれるフォルダIDに変更する（未設定の場合はDrive全体を検索）
 * 5. 「実行 > setupTrigger を実行」でトリガーを自動設定する
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントのID（URLの /d/ と /edit の間の文字列）
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 文字起こしファイルが置かれるフォルダのID（空文字列の場合はDrive全体を検索）
const TRANSCRIPT_FOLDER_ID = '';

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
    const content = getFileContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 末尾に区切り線を追加
    body.appendHorizontalRule();

    // 会議日ヘッダーを追加
    const headerText = fileDate
      ? `■ ${Utilities.formatDate(fileDate, 'Asia/Tokyo', 'yyyy/MM/dd')} 会議メモ`
      : `■ ${file.getName()}`;
    const heading = body.appendParagraph(headerText);
    heading.setHeading(DocumentApp.ParagraphHeading.HEADING2);

    // コンテンツをパラグラフ単位で追記
    const paragraphs = content.split(/\n\n+/);
    for (const para of paragraphs) {
      const trimmed = para.trim();
      if (trimmed) {
        body.appendParagraph(trimmed);
      }
    }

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
    updateSummaryDocTitle(latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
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
 * 全角括弧（）・半角括弧()の両方に対応
 */
function updateSummaryDocTitle(latestDate) {
  const file = DriveApp.getFileById(SUMMARY_DOC_ID);
  const currentTitle = file.getName();

  const year = latestDate.getFullYear();
  const month = String(latestDate.getMonth() + 1).padStart(2, '0');
  const day = String(latestDate.getDate()).padStart(2, '0');
  const newDateStr = `${year}/${month}/${day}`;

  // 末尾の括弧（全角・半角）を保持したまま日付部分を置換
  const closingParenMatch = currentTitle.match(/~[\d/年月日-]+([）)])/);
  const closingParen = closingParenMatch ? closingParenMatch[1] : '）';
  const newTitle = currentTitle.replace(/~[\d/年月日-]+[）)]/, `~${newDateStr}${closingParen}`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する（Google Docs・テキストファイル両対応）
 */
function findNewTranscriptFiles(processedIds) {
  const results = [];
  const mimeTypes = [
    'application/vnd.google-apps.document',
    'text/plain',
  ];

  for (const pattern of TRANSCRIPT_PATTERNS) {
    for (const mimeType of mimeTypes) {
      let query = `title contains '${pattern}' and mimeType = '${mimeType}' and trashed = false`;
      if (TRANSCRIPT_FOLDER_ID) {
        query += ` and '${TRANSCRIPT_FOLDER_ID}' in parents`;
      }
      const files = DriveApp.searchFiles(query);

      while (files.hasNext()) {
        const file = files.next();
        if (!processedIds.has(file.getId()) && file.getId() !== SUMMARY_DOC_ID) {
          results.push(file);
        }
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
 * ファイルの内容を取得する（Google Docs・テキストファイル両対応）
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

/**
 * 時間主導型トリガーをセットアップする（初回のみ実行）
 * checkNewMeetingTranscripts を1時間おきに自動実行する
 */
function setupTrigger() {
  // 既存の同名トリガーを削除（重複防止）
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'checkNewMeetingTranscripts') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // 1時間おきのトリガーを新規作成
  ScriptApp.newTrigger('checkNewMeetingTranscripts')
    .timeBased()
    .everyHours(1)
    .create();

  Logger.log('トリガーをセットアップしました（1時間おき）。');
}
