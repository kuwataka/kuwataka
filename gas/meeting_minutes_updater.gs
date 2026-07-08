/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 1. 「議事録まとめ」ドキュメントの末尾にその内容を追記し、ファイル名の最新会議日を更新する
 * 2. 追記した月が「議事録まとめ」の開始月と異なる場合は、新しい「議事録まとめ（開始日~最新会議日）」
 *    ドキュメントを自動作成し、以降はそちらに追記する（月替わりで新規ドキュメントに切り替え）
 * 3. 更新の都度、NotebookLMの「【KB】社内会議議事録」にソースを追加/更新してもらうよう
 *    通知メールを送信する（NotebookLM個人版にはソースを自動追加できる公開APIが無いため、
 *    最終ステップは手動対応を促す通知としている。NotebookLM Enterpriseを利用している場合は
 *    notebooks.sources.batchCreate API で自動化可能）
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付け、appsscript.json も差し替える
 * 3. SUMMARY_DOC_ID を最初の「議事録まとめ」ドキュメントのIDに変更する
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 *    （初回実行時にDrive・Documents・メール送信の権限承認が求められる）
 * 5. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 最初の「議事録まとめ」ドキュメントのID（URLの /d/ と /edit の間の文字列）
// 月替わりで新しいドキュメントが作られた後は、実際に追記対象となるドキュメントIDは
// PropertiesService（CURRENT_DOC_ID_KEY）で管理される。
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 「議事録まとめ」ドキュメントのタイトルに付ける接頭辞
const SUMMARY_DOC_TITLE_PREFIX = '議事録まとめ';

// NotebookLMのノートブック名（通知メールの文面に使用）
const NOTEBOOKLM_NAME = '【KB】社内会議議事録';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在追記対象になっている「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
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
  let summaryDocId = getCurrentSummaryDocId();
  let summaryDoc = DocumentApp.openById(summaryDocId);
  const transcriptFiles = findNewTranscriptFiles(processedIds, summaryDocId);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let startDate = extractStartDate_(summaryDoc.getName());
  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  let anyAppended = false;

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 会議日が現在のドキュメントの開始月と異なる月であれば、新しいドキュメントに切り替える
    if (fileDate && startDate && isDifferentMonth_(startDate, fileDate)) {
      if (anyAppended && latestMeetingDate) {
        updateSummaryDocTitle_(summaryDoc.getId(), latestMeetingDate);
      }
      summaryDoc.saveAndClose();

      summaryDoc = createNewMonthSummaryDoc_(summaryDoc, fileDate);
      summaryDocId = summaryDoc.getId();
      setCurrentSummaryDocId(summaryDocId);
      startDate = fileDate;
      latestMeetingDate = fileDate;
      anyAppended = false;
    }

    // 末尾に区切り線と内容を追記
    const body = summaryDoc.getBody();
    body.appendHorizontalRule();
    body.appendParagraph(content);
    anyAppended = true;

    // 処理済みとして記録
    processedIds.add(file.getId());

    if (fileDate && !startDate) {
      startDate = fileDate;
    }
    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()}`);
  }

  summaryDoc.saveAndClose();

  // ファイル名を更新
  if (latestMeetingDate) {
    updateSummaryDocTitle_(summaryDocId, latestMeetingDate);
  }

  saveProcessedIds(processedIds);

  // 「議事録まとめ」を更新したらNotebookLMへのソース追加/更新を促す通知を送る
  if (anyAppended) {
    const finalTitle = DriveApp.getFileById(summaryDocId).getName();
    notifyNotebookLmSourceUpdate_(summaryDocId, finalTitle);
  }

  Logger.log('処理が完了しました。');
}

/**
 * 議事録まとめのファイル名から開始日を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → Date(2025,4,19)
 */
function extractStartDate_(title) {
  const match = title.match(/[（(](\d{4})\/(\d{1,2})\/(\d{1,2})~/);
  if (match) {
    return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
  }
  return null;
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
 * 2つの日付が異なる年月かどうかを判定する
 */
function isDifferentMonth_(a, b) {
  return a.getFullYear() !== b.getFullYear() || a.getMonth() !== b.getMonth();
}

/**
 * Dateを "YYYY/MM/DD" 形式の文字列に変換する
 */
function formatDate_(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
}

/**
 * 議事録まとめのタイトルを最新会議日で更新する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → "議事録まとめ（2025/5/19~2026/05/18)"
 */
function updateSummaryDocTitle_(docId, latestDate) {
  const file = DriveApp.getFileById(docId);
  const currentTitle = file.getName();
  const newDateStr = formatDate_(latestDate);

  // "~日付)" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+\)/, `~${newDateStr})`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * 月をまたいだ際に、新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する。
 * 元のドキュメントと同じフォルダに配置する。
 */
function createNewMonthSummaryDoc_(previousDoc, startDate) {
  const dateStr = formatDate_(startDate);
  const newTitle = `${SUMMARY_DOC_TITLE_PREFIX}（${dateStr}~${dateStr})`;
  const newDoc = DocumentApp.create(newTitle);

  const newFile = DriveApp.getFileById(newDoc.getId());
  const parents = DriveApp.getFileById(previousDoc.getId()).getParents();
  if (parents.hasNext()) {
    const folder = parents.next();
    folder.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  Logger.log(`月が変わったため新規ドキュメントを作成: "${newTitle}"`);
  return newDoc;
}

/**
 * 現在追記対象になっている「議事録まとめ」ドキュメントIDを取得する
 */
function getCurrentSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(CURRENT_DOC_ID_KEY) || SUMMARY_DOC_ID;
}

/**
 * 現在追記対象になっている「議事録まとめ」ドキュメントIDを保存する
 */
function setCurrentSummaryDocId(docId) {
  PropertiesService.getScriptProperties().setProperty(CURRENT_DOC_ID_KEY, docId);
}

/**
 * 「議事録まとめ」を更新したことをNotebookLMへのソース追加/更新のために通知する。
 *
 * NotebookLM（個人版）にはソースを自動追加できる公開APIが無いため、実行者宛てに
 * 手動追加を依頼するメールを送信する。NotebookLM Enterpriseを利用している場合は、
 * notebooks.sources.batchCreate API (https://docs.cloud.google.com/gemini/enterprise/notebooklm-enterprise/docs/api-notebooks-sources)
 * を使ってこの通知を自動追加処理に置き換えられる。
 */
function notifyNotebookLmSourceUpdate_(docId, docTitle) {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    Logger.log('通知先メールアドレスを取得できませんでした。');
    return;
  }

  const docUrl = `https://docs.google.com/document/d/${docId}/edit`;
  const subject = `【要対応】NotebookLM「${NOTEBOOKLM_NAME}」にソースを追加してください`;
  const body = [
    '「議事録まとめ」ドキュメントが更新されました。',
    '',
    `ドキュメント: ${docTitle}`,
    `URL: ${docUrl}`,
    '',
    `NotebookLMの「${NOTEBOOKLM_NAME}」にソースとして追加（既存ソースの場合は再同期）してください。`,
    '※ NotebookLM個人版にはソースを自動追加できる公開APIが無いため、このメール通知で手動対応をお願いしています。',
  ].join('\n');

  try {
    MailApp.sendEmail(email, subject, body);
    Logger.log('NotebookLMソース追加のお知らせメールを送信しました。');
  } catch (e) {
    Logger.log(`通知メール送信エラー: ${e.message}`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds, excludeDocId) {
  const results = [];

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName();
      if (
        !processedIds.has(file.getId()) &&
        file.getId() !== excludeDocId &&
        name.indexOf(SUMMARY_DOC_TITLE_PREFIX) !== 0
      ) {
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
