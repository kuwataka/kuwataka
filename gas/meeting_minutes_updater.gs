/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、ファイル名の最新会議日を更新する。
 * 更新のたびにNotebookLMへソース追加が必要な旨を通知し、月が変わったら新規ドキュメントを作成する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. INITIAL_SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する（未設定なら現在アクティブなドキュメントのID）
 * 4. NOTEBOOKLM_NOTIFY_EMAIL に通知先メールアドレスを設定する（空の場合はスクリプト実行者宛）
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. installTrigger を一度実行してトリガーを設定する（「1時間おき」の時間主導型トリガー）
 *
 * 【NotebookLMについて】
 * NotebookLMにはソースを自動追加できる公開APIが無いため、このスクリプトは
 * ドキュメント更新のたびに通知メールを送るところまでを自動化する。
 * 実際の「【KB】社内会議議事録」へのソース追加/同期はNotebookLMの画面から手動で行う必要がある。
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 2回目以降の実行では ACTIVE_DOC_PROPERTY に保存された最新のIDが優先される。
const INITIAL_SUMMARY_DOC_ID = '1hYkzxYXMRAbEwCzwwD7WxvqKPceENAjzdTFZq35Z6OA';

// 現在アクティブな「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
const ACTIVE_DOC_PROPERTY = 'activeSummaryDocId';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 検索対象のファイルタイトルパターン（部分一致）
const TRANSCRIPT_PATTERNS = [
  'Gemini によるメモ',
  'Gemini によるノート',
  '文字起こし',
];

// 「議事録まとめ」ドキュメントのタイトルに使う接頭辞（この文字列で始まるファイルは文字起こしの検索対象から除外する）
const SUMMARY_DOC_TITLE_PREFIX = '議事録まとめ';

// NotebookLMのノートブック名（通知メール本文に表示するだけで、API連携はしていない）
const NOTEBOOKLM_NAME = '【KB】社内会議議事録';

// NotebookLM追加を促す通知の送信先。空文字の場合はスクリプト実行者のメールアドレスを使う。
const NOTEBOOKLM_NOTIFY_EMAIL = '';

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
  let activeDocId = getActiveSummaryDocId();
  let summaryDoc = DocumentApp.openById(activeDocId);

  const transcriptFiles = findNewTranscriptFiles(processedIds, activeDocId);
  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  let currentMonthKey = latestMeetingDate ? monthKey(latestMeetingDate) : null;
  let docHasUpdates = false;

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    const fileMonthKey = fileDate ? monthKey(fileDate) : null;

    // 月が変わったら、現在のドキュメントを確定させて新しいドキュメントを作成する
    if (fileMonthKey && currentMonthKey && fileMonthKey !== currentMonthKey) {
      if (docHasUpdates) {
        finalizeSummaryDoc(summaryDoc, latestMeetingDate);
      }

      const created = createNewSummaryDoc(fileDate, activeDocId);
      summaryDoc = created.doc;
      activeDocId = created.id;
      setActiveSummaryDocId(activeDocId);
      latestMeetingDate = null;
      docHasUpdates = false;
    }

    const body = summaryDoc.getBody();
    if (body.getNumChildren() > 0) {
      body.appendHorizontalRule();
    }
    body.appendParagraph(content);
    docHasUpdates = true;

    processedIds.add(file.getId());

    if (fileDate) {
      latestMeetingDate = fileDate;
      currentMonthKey = fileMonthKey;
    }

    Logger.log(`追記完了: ${file.getName()} → ${summaryDoc.getName()}`);
  }

  if (docHasUpdates) {
    finalizeSummaryDoc(summaryDoc, latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * ドキュメントを保存し、タイトルの最新会議日を更新し、NotebookLMへの追加を通知する
 */
function finalizeSummaryDoc(doc, latestDate) {
  doc.saveAndClose();

  if (latestDate) {
    updateSummaryDocTitle(doc.getId(), latestDate);
  }

  notifyNotebookLM(doc.getId());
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
 * 日付から "YYYY-MM" 形式の月キーを生成する（月が変わったかどうかの判定に使う）
 */
function monthKey(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
}

/**
 * 日付を "YYYY/MM/DD" 形式にフォーマットする
 */
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
}

/**
 * 議事録まとめのタイトルを最新会議日で更新する
 * 例: "議事録まとめ（2026/07/01~2026/07/01）" → "議事録まとめ（2026/07/01~2026/07/11）"
 * 全角カッコ「）」半角カッコ「)」のどちらの表記にも対応する。
 */
function updateSummaryDocTitle(docId, latestDate) {
  const file = DriveApp.getFileById(docId);
  const currentTitle = file.getName();
  const newDateStr = formatDate(latestDate);

  const newTitle = currentTitle.replace(/~[\d/年月日-]+([）)])/, `~${newDateStr}$1`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * 月が変わったタイミングで新しい「議事録まとめ」ドキュメントを作成する
 */
function createNewSummaryDoc(startDate, previousDocId) {
  const dateStr = formatDate(startDate);
  const title = `${SUMMARY_DOC_TITLE_PREFIX}（${dateStr}~${dateStr}）`;

  const newDoc = DocumentApp.create(title);
  const newFile = DriveApp.getFileById(newDoc.getId());

  const parentFolderId = getParentFolderId(previousDocId);
  if (parentFolderId) {
    const folder = DriveApp.getFolderById(parentFolderId);
    folder.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  // 前のドキュメントへの参照を先頭に残す（内容は複製しない）
  try {
    const previousFile = DriveApp.getFileById(previousDocId);
    newDoc.getBody().appendParagraph(
      `※ ${dateStr}以前の議事録は「${previousFile.getName()}」を参照: ${previousFile.getUrl()}`
    );
  } catch (e) {
    Logger.log(`前ドキュメントへの参照追加に失敗: ${e.message}`);
  }

  Logger.log(`新規ドキュメント作成: "${title}" (${newDoc.getId()})`);
  return { id: newDoc.getId(), doc: newDoc };
}

/**
 * 指定ファイルの親フォルダIDを取得する（無ければnull）
 */
function getParentFolderId(fileId) {
  const parents = DriveApp.getFileById(fileId).getParents();
  return parents.hasNext() ? parents.next().getId() : null;
}

/**
 * NotebookLMへのソース追加が必要な旨を通知する
 * NotebookLMには公開APIが無いため、実際の追加/同期操作は手動で行う必要がある。
 */
function notifyNotebookLM(docId) {
  const file = DriveApp.getFileById(docId);
  const recipient = NOTEBOOKLM_NOTIFY_EMAIL || Session.getActiveUser().getEmail();

  if (!recipient) {
    Logger.log('NotebookLM通知先のメールアドレスが取得できませんでした。');
    return;
  }

  const subject = `[議事録まとめ更新] NotebookLMへのソース追加をお願いします`;
  const body =
    `「${file.getName()}」を更新しました。\n\n` +
    `${file.getUrl()}\n\n` +
    `NotebookLMの「${NOTEBOOKLM_NAME}」ノートブックにソースとして追加（または既存ソースの同期）をお願いします。\n` +
    `※ NotebookLMには自動追加できるAPIが無いため、この通知メールが手動対応の代わりとなります。`;

  try {
    MailApp.sendEmail(recipient, subject, body);
    Logger.log(`NotebookLM通知メールを送信しました: ${recipient}`);
  } catch (e) {
    Logger.log(`NotebookLM通知メールの送信に失敗しました: ${e.message}`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds, activeDocId) {
  const results = [];

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      if (
        !processedIds.has(file.getId()) &&
        file.getId() !== activeDocId &&
        !file.getName().startsWith(SUMMARY_DOC_TITLE_PREFIX)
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
 * 現在アクティブな「議事録まとめ」ドキュメントIDをPropertiesServiceから取得する
 * 未設定の場合はINITIAL_SUMMARY_DOC_IDを初期値として保存する。
 */
function getActiveSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(ACTIVE_DOC_PROPERTY);
  if (!id) {
    id = INITIAL_SUMMARY_DOC_ID;
    props.setProperty(ACTIVE_DOC_PROPERTY, id);
  }
  return id;
}

/**
 * 現在アクティブな「議事録まとめ」ドキュメントIDをPropertiesServiceに保存する
 */
function setActiveSummaryDocId(id) {
  PropertiesService.getScriptProperties().setProperty(ACTIVE_DOC_PROPERTY, id);
}

/**
 * アクティブな「議事録まとめ」ドキュメントを手動で切り替える（メンテナンス用）
 */
function resetActiveSummaryDoc(newDocId) {
  setActiveSummaryDocId(newDocId);
  Logger.log(`アクティブなドキュメントを変更しました: ${newDocId}`);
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
 * checkNewMeetingTranscripts を1時間おきに実行する時間主導型トリガーを設定する（初回のみ手動実行）
 */
function installTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'checkNewMeetingTranscripts')
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('checkNewMeetingTranscripts')
    .timeBased()
    .everyHours(1)
    .create();

  Logger.log('トリガーを設定しました（1時間おき）。');
}
