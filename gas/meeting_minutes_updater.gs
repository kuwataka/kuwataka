/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら新規に「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する。
 * ドキュメントを更新（または新規作成）したら、NotebookLMの
 * 「【KB】社内会議議事録」への追加/同期を促す通知メールを送る
 * （NotebookLMには公開APIが無いため、ソース追加自体は手動対応が必要）。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. NOTIFICATION_EMAIL を通知を受け取るメールアドレスに変更する
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月が変わって新しいドキュメントが作成されると、以降は
// CURRENT_DOC_ID_KEY (Script Properties) の値が優先して使われる。
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// NotebookLMの追加/同期を促す通知メールの宛先とノートブック名
const NOTIFICATION_EMAIL = 'coopapa0420@gmail.com';
const NOTEBOOKLM_NAME = '【KB】社内会議議事録';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在アクティブな「議事録まとめ」ドキュメントIDを記録するキー
const CURRENT_DOC_ID_KEY = 'currentSummaryDocId';

// 現在アクティブなドキュメントが担当している年月（"yyyy-MM"）を記録するキー
const CURRENT_MONTH_KEY = 'currentSummaryMonth';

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
  ensureInitialized();

  const processedIds = getProcessedIds();
  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  const props = PropertiesService.getScriptProperties();
  let currentDocId = props.getProperty(CURRENT_DOC_ID_KEY);
  let anyAppended = false;
  let rolledOver = false;

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 月が変わっていたら新規ドキュメントを作成して切り替える
    if (fileDate && isNewMonth(fileDate)) {
      currentDocId = createNewSummaryDoc(fileDate);
      props.setProperty(CURRENT_DOC_ID_KEY, currentDocId);
      rolledOver = true;
      notifyNotebookLM(currentDocId, true);
    }

    const doc = DocumentApp.openById(currentDocId);
    const body = doc.getBody();

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);
    doc.saveAndClose();

    // 処理済みとして記録
    processedIds.add(file.getId());

    // ファイル名の最新会議日を更新
    if (fileDate) {
      updateSummaryDocTitle(currentDocId, fileDate);
    }

    anyAppended = true;
    Logger.log(`追記完了: ${file.getName()} → ${DriveApp.getFileById(currentDocId).getName()}`);
  }

  if (anyAppended && !rolledOver) {
    // 既存ドキュメントへの追記のみだった場合も、NotebookLM側の同期確認を促す
    notifyNotebookLM(currentDocId, false);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * 現在アクティブなドキュメントID/年月が未設定の場合に初期化する
 * （このスクリプトを初めて実行する時、または更新前の状態からの移行時のため）
 */
function ensureInitialized() {
  const props = PropertiesService.getScriptProperties();

  if (!props.getProperty(CURRENT_DOC_ID_KEY)) {
    props.setProperty(CURRENT_DOC_ID_KEY, SUMMARY_DOC_ID);
  }

  if (!props.getProperty(CURRENT_MONTH_KEY)) {
    const docId = props.getProperty(CURRENT_DOC_ID_KEY);
    const title = DriveApp.getFileById(docId).getName();
    const latest = extractCurrentLatestDate(title);
    if (latest) {
      props.setProperty(CURRENT_MONTH_KEY, Utilities.formatDate(latest, 'Asia/Tokyo', 'yyyy-MM'));
    }
  }
}

/**
 * 指定した会議日が、現在アクティブなドキュメントの担当年月と異なるかどうかを判定する。
 * 異なる場合は現在の担当年月をその会議日の年月に更新して true を返す。
 */
function isNewMonth(fileDate) {
  const props = PropertiesService.getScriptProperties();
  const fileMonth = Utilities.formatDate(fileDate, 'Asia/Tokyo', 'yyyy-MM');
  const storedMonth = props.getProperty(CURRENT_MONTH_KEY);

  if (storedMonth && storedMonth !== fileMonth) {
    props.setProperty(CURRENT_MONTH_KEY, fileMonth);
    return true;
  }

  if (!storedMonth) {
    props.setProperty(CURRENT_MONTH_KEY, fileMonth);
  }

  return false;
}

/**
 * 新しい月の「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する
 */
function createNewSummaryDoc(startDate) {
  const dateStr = formatDate(startDate);
  const title = `議事録まとめ（${dateStr}~${dateStr}）`;
  const doc = DocumentApp.create(title);
  Logger.log(`新規ドキュメント作成: ${title}`);
  return doc.getId();
}

/**
 * NotebookLMへの追加/同期を促す通知メールを送信する
 * （Apps ScriptからNotebookLMを直接操作する公開APIが存在しないため、手動対応の依頼となる）
 */
function notifyNotebookLM(docId, isNewDoc) {
  const file = DriveApp.getFileById(docId);
  const url = file.getUrl();
  const title = file.getName();

  const subject = isNewDoc
    ? `【要対応】NotebookLMに新しい議事録まとめを追加してください: ${title}`
    : `【要確認】議事録まとめを更新しました: ${title}`;

  const body = isNewDoc
    ? `月が変わったため、新しい「議事録まとめ」ドキュメントを作成しました。\n\n` +
      `NotebookLMの「${NOTEBOOKLM_NAME}」ノートブックに、このドキュメントを新しいソースとして追加してください。\n` +
      `（NotebookLMには公開APIが無いため、ソースの追加は手動で行う必要があります）\n\n` +
      `ドキュメント: ${url}`
    : `「${title}」に新しい会議内容を追記しました。\n\n` +
      `NotebookLMの「${NOTEBOOKLM_NAME}」ソースが最新の内容と同期されているかご確認ください。\n\n` +
      `ドキュメント: ${url}`;

  MailApp.sendEmail(NOTIFICATION_EMAIL, subject, body);
  Logger.log(`通知メール送信: ${subject}`);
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

  // "~日付)" または "~日付）" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+[)）]/, `~${newDateStr}）`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * Dateを "YYYY/MM/DD" 形式の文字列に変換する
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
  const currentDocId = PropertiesService.getScriptProperties().getProperty(CURRENT_DOC_ID_KEY);

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      if (!processedIds.has(file.getId()) && file.getId() !== currentDocId) {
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
