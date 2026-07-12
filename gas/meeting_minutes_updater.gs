/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら自動的に新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する。
 * 更新のたびに、NotebookLMの「【KB】社内会議議事録」へソースを反映してほしい旨のリマインドメールを送る
 * （NotebookLMにはDrive更新を自動同期する公開APIが無いため、ソース追加自体は手動対応が必要）。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 5. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月替わりで新しいドキュメントが作られた後は CURRENT_DOC_ID_KEY の値が優先される
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在アクティブな「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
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
  let body = summaryDoc.getBody();

  const transcriptFiles = findNewTranscriptFiles(processedIds, summaryDocId);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  let docTouched = false;

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 月が変わっていたら、それまでの更新を確定させてから新しいまとめドキュメントを作成する
    if (fileDate && isNewMonth(latestMeetingDate, fileDate)) {
      if (docTouched) {
        finalizeSummaryDoc(summaryDoc, summaryDocId, latestMeetingDate);
        docTouched = false;
      }

      summaryDocId = createNewSummaryDoc(fileDate, summaryDocId);
      setCurrentSummaryDocId(summaryDocId);
      summaryDoc = DocumentApp.openById(summaryDocId);
      body = summaryDoc.getBody();
      latestMeetingDate = fileDate;
    }

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);
    docTouched = true;

    // 処理済みとして記録
    processedIds.add(file.getId());

    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()} → ${summaryDoc.getName()}`);
  }

  if (docTouched) {
    finalizeSummaryDoc(summaryDoc, summaryDocId, latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * ドキュメントを保存し、タイトルを最新日付に更新し、NotebookLM反映のリマインドを送る
 */
function finalizeSummaryDoc(doc, docId, latestMeetingDate) {
  doc.saveAndClose();

  if (latestMeetingDate) {
    updateSummaryDocTitle(docId, latestMeetingDate);
  }

  notifyNotebookLmReminder(docId);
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
 * 新しい会議日が、現在の最新会議日と異なる月かどうかを判定する
 */
function isNewMonth(latestMeetingDate, fileDate) {
  if (!latestMeetingDate) return false;
  return (
    fileDate.getFullYear() !== latestMeetingDate.getFullYear() ||
    fileDate.getMonth() !== latestMeetingDate.getMonth()
  );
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
 * 月が変わったタイミングで新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する
 * 元のドキュメントと同じフォルダに配置し、新しいドキュメントIDを返す
 */
function createNewSummaryDoc(startDate, previousDocId) {
  const startDateStr = formatDate(startDate);
  const title = `議事録まとめ（${startDateStr}~${startDateStr})`;

  const newDoc = DocumentApp.create(title);
  const newFile = DriveApp.getFileById(newDoc.getId());

  // 元のドキュメントと同じフォルダに移動する（マイドライブ直下から移す）
  const previousFile = DriveApp.getFileById(previousDocId);
  const parents = previousFile.getParents();
  let movedToFolder = false;
  while (parents.hasNext()) {
    const folder = parents.next();
    folder.addFile(newFile);
    movedToFolder = true;
  }
  if (movedToFolder) {
    DriveApp.getRootFolder().removeFile(newFile);
  }

  Logger.log(`月替わりのため新規ドキュメントを作成: "${title}" (${newDoc.getId()})`);
  return newDoc.getId();
}

/**
 * NotebookLMの「【KB】社内会議議事録」にソースを反映してもらうためのリマインドメールを送る
 * NotebookLMにはDrive更新を自動検知してソースを追加/再同期する公開APIが提供されていないため、
 * この手順は担当者による手動対応が必要。メールで対応依頼を通知する。
 */
function notifyNotebookLmReminder(docId) {
  try {
    const file = DriveApp.getFileById(docId);
    const recipient = Session.getEffectiveUser().getEmail();
    if (!recipient) {
      Logger.log('通知先メールアドレスを取得できませんでした。');
      return;
    }

    MailApp.sendEmail({
      to: recipient,
      subject: `【要対応】NotebookLMソース更新: ${file.getName()}`,
      body:
        `「${file.getName()}」を更新しました。\n\n` +
        `NotebookLMの「【KB】社内会議議事録」を開き、このドキュメントをソースとして追加（既に追加済みの場合は再同期）してください。\n\n` +
        `ドキュメント: ${file.getUrl()}\n\n` +
        `※ NotebookLMにはDriveの更新を自動反映する公開APIが無いため、この手順は手動対応が必要です。`,
    });
    Logger.log('NotebookLM更新リマインドメールを送信しました。');
  } catch (e) {
    Logger.log(`リマインドメール送信エラー: ${e.message}`);
  }
}

/**
 * Dateを "YYYY/MM/DD" 形式の文字列にフォーマットする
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
function findNewTranscriptFiles(processedIds, summaryDocId) {
  const results = [];

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      if (!processedIds.has(file.getId()) && file.getId() !== summaryDocId) {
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
 * 現在アクティブな「議事録まとめ」ドキュメントIDを取得する
 * 月替わりで新規作成されていればそのIDを、なければ初期設定のSUMMARY_DOC_IDを返す
 */
function getCurrentSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(CURRENT_DOC_ID_KEY) || SUMMARY_DOC_ID;
}

/**
 * 現在アクティブな「議事録まとめ」ドキュメントIDを保存する
 */
function setCurrentSummaryDocId(docId) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(CURRENT_DOC_ID_KEY, docId);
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
 * 現在アクティブなドキュメントIDの記録をリセットする
 * （SUMMARY_DOC_IDを起点に戻したい場合に使用）
 */
function resetCurrentSummaryDoc() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(CURRENT_DOC_ID_KEY);
  Logger.log('現在のまとめドキュメントの記録をリセットしました。');
}
