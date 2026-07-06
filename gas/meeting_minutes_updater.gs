/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを作成し、
 * それ以降はそちらに追記していく。
 * ドキュメントを更新（追記 or 新規作成）したら、NotebookLMの
 * 【KB】社内会議議事録にソースとして反映してもらうためのリマインドメールを送る
 * （NotebookLMには2026年1月時点で公開APIが存在しないため、ソース追加/同期は手動対応が必要）。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. NOTIFY_EMAIL を通知を受け取りたいメールアドレスに変更する（空なら実行アカウント宛）
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月をまたいで新しいドキュメントが作られた後は、実際に追記されるのは
// ACTIVE_DOC_ID_KEY に保存されているドキュメントIDになる。
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// NotebookLM更新リマインドメールの宛先（空文字なら実行アカウント宛に送る）
const NOTIFY_EMAIL = '';

// ドキュメントタイトルの接頭辞（このパターンに一致するファイルは文字起こし検索の対象外にする）
const SUMMARY_DOC_TITLE_PREFIX = '議事録まとめ';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在追記対象になっている「議事録まとめ」ドキュメントIDを記録するキー
const ACTIVE_DOC_ID_KEY = 'activeSummaryDocId';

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
  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  // docId -> { isNew, title, latestDate } の更新サマリ（通知メール用）
  const updatedDocs = {};

  let activeDocId = getActiveDocId();
  let activeDoc = DocumentApp.openById(activeDocId);
  let activeBody = activeDoc.getBody();
  let activeLatestDate = extractCurrentLatestDate(activeDoc.getName());

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 月が変わっていたら新しい「議事録まとめ」ドキュメントを作成して切り替える
    if (fileDate && activeLatestDate &&
        (fileDate.getFullYear() !== activeLatestDate.getFullYear() ||
         fileDate.getMonth() !== activeLatestDate.getMonth()) &&
        fileDate > activeLatestDate) {
      activeDoc.saveAndClose();

      const newDocId = createNewSummaryDoc(fileDate, activeDocId);
      activeDocId = newDocId;
      setActiveDocId(activeDocId);
      activeDoc = DocumentApp.openById(activeDocId);
      activeBody = activeDoc.getBody();
      activeLatestDate = fileDate;

      updatedDocs[activeDocId] = { isNew: true };
      Logger.log(`月が変わったため新規ドキュメントを作成しました: ${activeDoc.getName()}`);
    }

    // 末尾に区切り線と内容を追記
    activeBody.appendHorizontalRule();
    activeBody.appendParagraph(content);

    // 処理済みとして記録
    processedIds.add(file.getId());

    if (fileDate && (!activeLatestDate || fileDate > activeLatestDate)) {
      activeLatestDate = fileDate;
    }

    const summary = updatedDocs[activeDocId] || { isNew: false };
    summary.latestDate = activeLatestDate;
    updatedDocs[activeDocId] = summary;

    Logger.log(`追記完了: ${file.getName()}`);
  }

  activeDoc.saveAndClose();

  // 更新した各ドキュメントのファイル名を最新会議日で更新
  for (const docId of Object.keys(updatedDocs)) {
    const info = updatedDocs[docId];
    if (info.latestDate) {
      info.title = updateSummaryDocTitle(docId, info.latestDate);
    }
  }

  saveProcessedIds(processedIds);

  notifyNotebookLMUpdate(updatedDocs);

  Logger.log('処理が完了しました。');
}

/**
 * 現在アクティブな「議事録まとめ」ドキュメントIDを取得する
 * （未設定の場合はSUMMARY_DOC_IDを初期値として保存する）
 */
function getActiveDocId() {
  const props = PropertiesService.getScriptProperties();
  const stored = props.getProperty(ACTIVE_DOC_ID_KEY);
  if (stored) return stored;
  props.setProperty(ACTIVE_DOC_ID_KEY, SUMMARY_DOC_ID);
  return SUMMARY_DOC_ID;
}

/**
 * アクティブな「議事録まとめ」ドキュメントIDを更新する
 */
function setActiveDocId(docId) {
  PropertiesService.getScriptProperties().setProperty(ACTIVE_DOC_ID_KEY, docId);
}

/**
 * 月が変わったときに新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する。
 * 元のドキュメントと同じ親フォルダに配置する。
 */
function createNewSummaryDoc(startDate, previousDocId) {
  const title = `${SUMMARY_DOC_TITLE_PREFIX}（${formatDate(startDate)}~${formatDate(startDate)})`;
  const newDoc = DocumentApp.create(title);
  const newFile = DriveApp.getFileById(newDoc.getId());

  const previousFile = DriveApp.getFileById(previousDocId);
  const parents = previousFile.getParents();
  let hasParent = false;
  while (parents.hasNext()) {
    const folder = parents.next();
    folder.addFile(newFile);
    hasParent = true;
  }
  if (hasParent) {
    DriveApp.getRootFolder().removeFile(newFile);
  }

  return newDoc.getId();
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
 * 指定したドキュメントのタイトルを最新会議日で更新する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → "議事録まとめ（2025/5/19~2026/05/18)"
 * 戻り値: 更新後（変更がなければ現在の）タイトル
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
  return newTitle;
}

/**
 * Date を YYYY/MM/DD 形式の文字列に変換する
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
      if (!processedIds.has(file.getId()) && file.getName().indexOf(SUMMARY_DOC_TITLE_PREFIX) !== 0) {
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
 * 「議事録まとめ」ドキュメントを更新したことをメールで通知する。
 * NotebookLMには2026年1月時点でソースを自動追加/同期する公開APIが存在しないため、
 * 【KB】社内会議議事録への反映は手動対応が必要になる旨を案内する。
 */
function notifyNotebookLMUpdate(updatedDocs) {
  const docIds = Object.keys(updatedDocs);
  if (docIds.length === 0) return;

  const recipient = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
  if (!recipient) return;

  const lines = docIds.map(docId => {
    const info = updatedDocs[docId];
    const url = `https://docs.google.com/document/d/${docId}/edit`;
    const action = info.isNew ? '新規作成' : '追記';
    return `- [${action}] ${info.title || docId}\n  ${url}`;
  });

  const body =
    '「議事録まとめ」ドキュメントを更新しました。\n\n' +
    lines.join('\n\n') +
    '\n\n' +
    'NotebookLMにはソースを自動追加/同期する公開APIが現時点で存在しないため、\n' +
    '下記を手動で行ってください。\n' +
    '- 新規作成されたドキュメントがある場合: NotebookLM「【KB】社内会議議事録」にソースとして追加\n' +
    '- 既存ドキュメントに追記した場合: 該当ソースの「同期」を実行';

  MailApp.sendEmail(recipient, '【議事録まとめ】更新のお知らせ（NotebookLM反映が必要です）', body);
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
