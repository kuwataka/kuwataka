/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを新規作成し、
 * 以降はそちらに追記する。
 *
 * NotebookLMの【KB】社内会議議事録への追加/同期は、外部から操作できる公開APIが
 * 無いため自動化できない。代わりに、対応が必要になるたびにスクリプト実行者へ
 * メールでリマインドする（新規ドキュメント作成時はソース追加、それ以外は同期を依頼）。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. INITIAL_SUMMARY_DOC_ID を現在の「議事録まとめ」ドキュメントのIDに変更する
 *    （以降はスクリプトが内部で最新のドキュメントIDを管理する）
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 *    （初回実行時にDrive/Documents/メール送信の権限承認を求められる）
 * 5. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 2回目以降の実行では、実際に使うドキュメントIDはスクリプトプロパティで管理される。
const INITIAL_SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 現在アクティブな「議事録まとめ」ドキュメントIDを保存するスクリプトプロパティのキー
const SUMMARY_DOC_ID_PROP_KEY = 'summaryDocId';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// ソースを追加/同期してほしいNotebookLMのノートブック名（メール通知用）
const NOTEBOOKLM_KB_NAME = '【KB】社内会議議事録';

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
  let summaryDocId = getActiveSummaryDocId();
  let summaryDoc = DocumentApp.openById(summaryDocId);
  const transcriptFiles = findNewTranscriptFiles(processedIds, summaryDocId);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  let body = summaryDoc.getBody();
  let rolledOver = false;

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 月が変わっていたら新しい「議事録まとめ」ドキュメントを作成して切り替える
    if (fileDate && shouldRollOverToNewMonth(latestMeetingDate, fileDate)) {
      summaryDoc.saveAndClose();

      summaryDocId = createNewMonthlySummaryDoc(summaryDocId, fileDate);
      setActiveSummaryDocId(summaryDocId);
      summaryDoc = DocumentApp.openById(summaryDocId);
      body = summaryDoc.getBody();
      latestMeetingDate = fileDate;
      rolledOver = true;

      Logger.log(`月が変わったため新規ドキュメントを作成しました: ${summaryDoc.getName()}`);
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
    updateSummaryDocTitle(summaryDocId, latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  notifyNotebookLmUpdateNeeded(summaryDocId, rolledOver);
  Logger.log('処理が完了しました。');
}

/**
 * 現在アクティブな「議事録まとめ」ドキュメントIDを取得する
 * （スクリプトプロパティに未設定なら初期IDで初期化する）
 */
function getActiveSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  let docId = props.getProperty(SUMMARY_DOC_ID_PROP_KEY);
  if (!docId) {
    docId = INITIAL_SUMMARY_DOC_ID;
    props.setProperty(SUMMARY_DOC_ID_PROP_KEY, docId);
  }
  return docId;
}

/**
 * 現在アクティブな「議事録まとめ」ドキュメントIDをスクリプトプロパティに保存する
 */
function setActiveSummaryDocId(docId) {
  PropertiesService.getScriptProperties().setProperty(SUMMARY_DOC_ID_PROP_KEY, docId);
}

/**
 * 会議日が現在の「議事録まとめ」ドキュメントの月と異なる（かつ後の月である）かを判定する
 */
function shouldRollOverToNewMonth(currentLatestDate, fileDate) {
  if (!currentLatestDate) return false;
  const currentKey = currentLatestDate.getFullYear() * 12 + currentLatestDate.getMonth();
  const fileKey = fileDate.getFullYear() * 12 + fileDate.getMonth();
  return fileKey > currentKey;
}

/**
 * 新しい月の「議事録まとめ（開始日~最新会議日）」ドキュメントを、
 * 既存ドキュメントと同じフォルダに作成する
 */
function createNewMonthlySummaryDoc(oldDocId, startDate) {
  const oldFile = DriveApp.getFileById(oldDocId);
  const dateStr = formatDate(startDate);
  const newTitle = `議事録まとめ（${dateStr}~${dateStr}）`;

  const newDoc = DocumentApp.create(newTitle);
  const newFile = DriveApp.getFileById(newDoc.getId());

  const parents = oldFile.getParents();
  let movedToFolder = false;
  while (parents.hasNext()) {
    parents.next().addFile(newFile);
    movedToFolder = true;
  }
  if (movedToFolder) {
    DriveApp.getRootFolder().removeFile(newFile);
  }

  return newDoc.getId();
}

/**
 * 日付をYYYY/MM/DD形式の文字列にフォーマットする
 */
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → Date(2026,4,11)
 */
function extractCurrentLatestDate(title) {
  // 末尾の日付部分を抽出: ~YYYY/M/D）または ~YYYY/M/D) のパターン（全角/半角括弧どちらも許容）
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
 */
function updateSummaryDocTitle(docId, latestDate) {
  const file = DriveApp.getFileById(docId);
  const currentTitle = file.getName();
  const newDateStr = formatDate(latestDate);

  // "~日付）" または "~日付)" の部分を置換（全角/半角括弧どちらも許容し、全角で統一する）
  const newTitle = currentTitle.replace(/~[\d/年月日-]+[）)]$/, `~${newDateStr}）`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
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
 * NotebookLMへの対応が必要なことをメールでリマインドする
 * （NotebookLMには外部からソースを追加/同期する公開APIが無いため、手動対応が必要）
 */
function notifyNotebookLmUpdateNeeded(docId, isNewDoc) {
  try {
    const file = DriveApp.getFileById(docId);
    const email = Session.getActiveUser().getEmail();
    if (!email) {
      Logger.log('通知先メールアドレスを取得できなかったため、NotebookLM通知をスキップしました。');
      return;
    }

    const subject = isNewDoc
      ? `[要対応] NotebookLM「${NOTEBOOKLM_KB_NAME}」に新しいソースを追加してください`
      : `[要対応] NotebookLM「${NOTEBOOKLM_KB_NAME}」のソースを同期してください`;

    const body = isNewDoc
      ? '議事録まとめの月が切り替わり、新しいドキュメントが作成されました。\n\n' +
        `NotebookLM「${NOTEBOOKLM_KB_NAME}」を開き、以下のドキュメントを新規ソースとして追加してください。\n` +
        '（NotebookLMには外部から自動でソースを追加するAPIが無いため、手動対応が必要です）\n\n' +
        `ドキュメント名: ${file.getName()}\n` +
        `URL: ${file.getUrl()}`
      : '議事録まとめドキュメントが更新されました。\n\n' +
        `NotebookLM「${NOTEBOOKLM_KB_NAME}」を開き、既存ソース「${file.getName()}」の同期（Sync）ボタンを押して最新内容を反映してください。\n` +
        '（NotebookLMには外部から自動でソースを同期するAPIが無いため、手動対応が必要です）\n\n' +
        `URL: ${file.getUrl()}`;

    MailApp.sendEmail(email, subject, body);
    Logger.log('NotebookLM対応のリマインドメールを送信しました。');
  } catch (e) {
    Logger.log(`NotebookLM通知メール送信エラー: ${e.message}`);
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
