/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google MeetのGeminiメモ・文字起こしファイルがDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. appsscript.json の内容も上書きする（oauthScopes を含む）
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 5. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 *
 * 【ファイル名の形式】
 * 「議事録まとめ（2025/5/19~YYYY/MM/DD）」
 * ※ 括弧は全角（　）を使用
 */

// ========== 設定 ==========

/**
 * 「議事録まとめ」ドキュメントのID
 * URLの /d/ と /edit の間の文字列
 * 現在: 「議事録まとめ（2025/5/19~2026/05/18）」
 */
const SUMMARY_DOC_ID = '1q4zbeM2cP9GFE_nwi0T-LLb-iH2kzCCFH6DfiWxATqY';

/**
 * 処理済みファイルIDを記録するPropertiesServiceのキー
 */
const PROCESSED_KEY = 'processedTranscriptIds';

/**
 * 検索対象のファイルタイトルパターン（いずれかを含むファイルが対象）
 * Google MeetのGeminiメモは "Gemini によるメモ" または "Transcript" を含む
 */
const TRANSCRIPT_PATTERNS = [
  'Gemini によるメモ',
  'Gemini によるノート',
  'Transcript',
  '文字起こし',
];

/**
 * ファイルタイトルから会議日を抽出する正規表現パターン（優先順）
 * 例:
 *   " 2026/05/27 10:01 JST に開始した会議 - Gemini によるメモ"
 *   "ブライナリー&ノウハウバンク - 2026/01/26 12:00 JST～Transcript"
 */
const DATE_PATTERNS = [
  /(\d{4})\/(\d{1,2})\/(\d{1,2})/,      // 2026/05/27 または 2026/5/7
  /(\d{4})-(\d{1,2})-(\d{1,2})/,        // 2026-05-27
  /(\d{4})年(\d{1,2})月(\d{1,2})日/,    // 2026年5月27日
];

// =========================================

/**
 * メインエントリポイント
 * 新しい文字起こしファイルをチェックし、未処理のものを議事録まとめに追記する
 */
function checkNewMeetingTranscripts() {
  const processedIds = getProcessedIds();
  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  Logger.log(`${transcriptFiles.length} 件の新しいファイルを検出しました。`);

  // 作成日の古い順に処理（時系列順に追記するため）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  const summaryDoc = DocumentApp.openById(SUMMARY_DOC_ID);
  const body = summaryDoc.getBody();

  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (content === null) {
      Logger.log(`内容を取得できませんでした（スキップ）: ${file.getName()}`);
      processedIds.add(file.getId()); // スキップしても処理済みとして記録
      continue;
    }

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);

    // 処理済みとして記録
    processedIds.add(file.getId());

    // 最新日付を更新
    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()} (会議日: ${fileDate ? formatDate(fileDate) : '不明'})`);
  }

  summaryDoc.saveAndClose();

  // ファイル名の日付部分を更新
  if (latestMeetingDate) {
    updateSummaryDocTitle(latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('全処理が完了しました。');
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 対応フォーマット:
 *   「議事録まとめ（2025/5/19~2026/05/18）」  ← 全角括弧
 *   「議事録まとめ（2025/5/19~2026/05/18)」   ← 半角括弧も対応
 */
function extractCurrentLatestDate(title) {
  // ~YYYY/MM/DD の後に全角または半角の閉じ括弧が来るパターン
  const match = title.match(/~(\d{4})\/(\d{1,2})\/(\d{1,2})[）)]/);
  if (match) {
    const year = parseInt(match[1]);
    const month = parseInt(match[2]) - 1; // Dateは0始まり
    const day = parseInt(match[3]);
    return new Date(year, month, day);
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
      const month = parseInt(match[2]) - 1; // Dateは0始まり
      const day = parseInt(match[3]);
      // 妥当な日付か確認（例: 2020年以降）
      if (year >= 2020 && year <= 2099) {
        return new Date(year, month, day);
      }
    }
  }
  return null;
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
 * 議事録まとめのタイトルを最新会議日で更新する
 *
 * 変更例:
 *   「議事録まとめ（2025/5/19~2026/05/18）」
 *   → 「議事録まとめ（2025/5/19~2026/05/27）」
 *
 * 全角括弧と半角括弧の両方に対応する
 */
function updateSummaryDocTitle(latestDate) {
  const file = DriveApp.getFileById(SUMMARY_DOC_ID);
  const currentTitle = file.getName();
  const newDateStr = formatDate(latestDate);

  // "~日付）" または "~日付)" の部分を新しい日付に置換
  // 全角閉じ括弧（）と半角閉じ括弧 ) の両方に対応
  let newTitle = currentTitle
    .replace(/~[\d/年月日-]+）/, `~${newDateStr}）`)
    .replace(/~[\d/年月日-]+\)/, `~${newDateStr})`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名を更新しました:\n  変更前: "${currentTitle}"\n  変更後: "${newTitle}"`);
  } else {
    Logger.log(`ファイル名に変更なし（既に最新）: "${currentTitle}"`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する
 * - TRANSCRIPT_PATTERNS のいずれかをタイトルに含むGoogleドキュメント
 * - まだ processedIds に含まれていないもの
 * - SUMMARY_DOC_ID 自身は除外
 */
function findNewTranscriptFiles(processedIds) {
  const foundMap = new Map(); // 重複排除用

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document' and trashed = false`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      const id = file.getId();

      if (id === SUMMARY_DOC_ID) continue;        // まとめ自身は除外
      if (processedIds.has(id)) continue;          // 処理済みは除外
      if (foundMap.has(id)) continue;              // 重複除外

      foundMap.set(id, file);
    }
  }

  return [...foundMap.values()];
}

/**
 * Google DocumentファイルからプレーンテキストでBodyを取得する
 * 取得できなかった場合は null を返す
 */
function getDocumentContent(file) {
  try {
    const doc = DocumentApp.openById(file.getId());
    const text = doc.getBody().getText().trim();
    if (!text) {
      Logger.log(`ファイルの内容が空でした: ${file.getName()}`);
      return null;
    }
    return text;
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
  } catch (e) {
    Logger.log('processedIds のパースに失敗。空Setで初期化します。');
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
 * 処理済み記録をリセットする
 * 全ファイルを再処理したい場合（デバッグ・初期化時）に使用
 */
function resetProcessedIds() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROCESSED_KEY);
  Logger.log('処理済みIDをリセットしました。次回実行時に全ファイルが再処理されます。');
}

/**
 * 現在のSUMMARY_DOC_IDが正しく設定されているかテストする
 */
function testDocumentAccess() {
  try {
    const doc = DocumentApp.openById(SUMMARY_DOC_ID);
    Logger.log(`✅ ドキュメントへのアクセス成功: "${doc.getName()}"`);
    Logger.log(`   現在の最新日付: ${extractCurrentLatestDate(doc.getName())}`);
  } catch (e) {
    Logger.log(`❌ ドキュメントへのアクセス失敗: ${e.message}`);
    Logger.log('SUMMARY_DOC_ID を確認してください。');
  }
}
