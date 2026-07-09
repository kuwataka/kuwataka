/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら新しい「議事録まとめ」ドキュメントを自動作成する。
 * 更新のたびに、NotebookLMへのソース追加を促すメールを送信する
 * （NotebookLMの個人向け版には2026年7月時点で公開APIが無いため、
 * 　ソース追加自体は自動化できず手動対応が必要）。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. INITIAL_SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 必要であれば NOTIFICATION_EMAIL に通知先メールアドレスを設定する
 *    （空のままなら実行アカウント自身に通知される）
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 *
 * 【NotebookLMについて】
 * NotebookLM（個人版）にはソースを自動追加できる公開APIが無いため、
 * このスクリプトは更新内容をメールで通知するのみ。
 * メール受信後、手動で対象ドキュメントをNotebookLMの
 * 「【KB】社内会議議事録」にソースとして追加/更新すること。
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月が変わって新規ドキュメントが作られると、以降は
// PropertiesService に保存された最新のIDが使われる。
const INITIAL_SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 現在の「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
const CURRENT_DOC_KEY = 'currentSummaryDocId';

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

// 議事録まとめドキュメントの名前プレフィックス（新規作成・除外判定に使用）
const SUMMARY_DOC_PREFIX = '議事録まとめ';

// NotebookLMの対象ノートブック名（通知メールの文面で使用）
const NOTEBOOKLM_KB_NAME = '【KB】社内会議議事録';

// 通知先メールアドレス（空の場合はスクリプト実行アカウントに送信）
const NOTIFICATION_EMAIL = '';

// =========================================

/**
 * メインエントリポイント: 新しい文字起こしファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const processedIds = getProcessedIds();
  let summaryDocId = getCurrentSummaryDocId();
  let summaryDoc = DocumentApp.openById(summaryDocId);
  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  let periodYear = latestMeetingDate ? latestMeetingDate.getFullYear() : new Date().getFullYear();
  let periodMonth = latestMeetingDate ? latestMeetingDate.getMonth() : new Date().getMonth();

  let body = summaryDoc.getBody();
  let docTouched = false;
  const updatedDocIds = [];
  const newlyCreatedDocIds = [];

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 月が変わっていたら、現在のドキュメントを確定して新しいドキュメントを作成する
    if (fileDate && (fileDate.getFullYear() !== periodYear || fileDate.getMonth() !== periodMonth)) {
      if (docTouched) {
        finalizeSummaryDoc(summaryDoc, summaryDocId, latestMeetingDate, updatedDocIds);
      }

      const newDoc = createNewMonthlySummaryDoc(summaryDocId, fileDate);
      summaryDocId = newDoc.getId();
      summaryDoc = newDoc;
      body = summaryDoc.getBody();
      setCurrentSummaryDocId(summaryDocId);

      periodYear = fileDate.getFullYear();
      periodMonth = fileDate.getMonth();
      latestMeetingDate = null;
      docTouched = false;
      newlyCreatedDocIds.push(summaryDocId);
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

    Logger.log(`追記完了: ${file.getName()}`);
  }

  if (docTouched) {
    finalizeSummaryDoc(summaryDoc, summaryDocId, latestMeetingDate, updatedDocIds);
  }

  saveProcessedIds(processedIds);

  if (updatedDocIds.length > 0) {
    notifyNotebookLMUpdate(updatedDocIds, newlyCreatedDocIds);
  }

  Logger.log('処理が完了しました。');
}

/**
 * ドキュメントを保存し、ファイル名の最新会議日を更新する
 */
function finalizeSummaryDoc(doc, docId, latestMeetingDate, updatedDocIdsOut) {
  doc.saveAndClose();
  if (latestMeetingDate) {
    updateSummaryDocTitle(docId, latestMeetingDate);
  }
  updatedDocIdsOut.push(docId);
}

/**
 * 現在の「議事録まとめ」ドキュメントIDを取得する
 * （PropertiesServiceに保存されていなければ初期IDを使う）
 */
function getCurrentSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(CURRENT_DOC_KEY) || INITIAL_SUMMARY_DOC_ID;
}

/**
 * 現在の「議事録まとめ」ドキュメントIDを保存する
 */
function setCurrentSummaryDocId(docId) {
  PropertiesService.getScriptProperties().setProperty(CURRENT_DOC_KEY, docId);
}

/**
 * 新しい月の「議事録まとめ」ドキュメントを作成し、
 * 既存ドキュメントと同じフォルダに配置する
 */
function createNewMonthlySummaryDoc(oldDocId, firstMeetingDate) {
  const year = firstMeetingDate.getFullYear();
  const month = firstMeetingDate.getMonth() + 1;
  const day = firstMeetingDate.getDate();
  const startDateStr = `${year}/${month}/${day}`;
  const endDateStr = `${year}/${String(month).padStart(2, '0')}/${String(day).padStart(2, '0')}`;
  const title = `${SUMMARY_DOC_PREFIX}（${startDateStr}~${endDateStr})`;

  const newDoc = DocumentApp.create(title);
  const newFile = DriveApp.getFileById(newDoc.getId());

  const oldFile = DriveApp.getFileById(oldDocId);
  const parents = oldFile.getParents();
  if (parents.hasNext()) {
    const folder = parents.next();
    folder.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  Logger.log(`新しい月次まとめドキュメントを作成: "${title}" (${newDoc.getId()})`);
  return newDoc;
}

/**
 * 議事録まとめドキュメントの更新をNotebookLMへのソース追加担当者に通知する
 *
 * NotebookLM（個人版）にはソースを自動追加できる公開APIが無いため、
 * このスクリプトは自動追加を行わず、手動対応を促すメール通知のみ行う。
 */
function notifyNotebookLMUpdate(updatedDocIds, newlyCreatedDocIds) {
  const email = NOTIFICATION_EMAIL || Session.getEffectiveUser().getEmail();
  if (!email) {
    Logger.log('通知先メールアドレスが特定できなかったため、通知をスキップしました。');
    return;
  }

  const uniqueIds = [...new Set(updatedDocIds)];
  const lines = uniqueIds.map(docId => {
    const file = DriveApp.getFileById(docId);
    const isNew = newlyCreatedDocIds.includes(docId);
    return `- ${file.getName()}${isNew ? '（新規作成）' : ''}\n  ${file.getUrl()}`;
  });

  const body =
    `議事録まとめドキュメントを更新しました。\n\n` +
    `${lines.join('\n')}\n\n` +
    `NotebookLMには公開APIによるソース自動追加の手段が無いため、` +
    `お手数ですが上記ドキュメントをNotebookLMの「${NOTEBOOKLM_KB_NAME}」に` +
    `ソースとして追加・更新してください` +
    `（新規作成されたドキュメントは新しいソースとして追加してください）。`;

  MailApp.sendEmail(email, '【要対応】議事録まとめ更新 - NotebookLMへのソース追加', body);
  Logger.log(`NotebookLM追加依頼メールを送信しました: ${email}`);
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

  const year = latestDate.getFullYear();
  const month = String(latestDate.getMonth() + 1).padStart(2, '0');
  const day = String(latestDate.getDate()).padStart(2, '0');
  const newDateStr = `${year}/${month}/${day}`;

  // "~日付)" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+\)/, `~${newDateStr})`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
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
      // 「議事録まとめ」ドキュメント自身（過去の月次分含む）は対象外
      if (!processedIds.has(file.getId()) && !file.getName().startsWith(SUMMARY_DOC_PREFIX)) {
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
