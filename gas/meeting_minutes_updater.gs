/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月をまたいだ会議を検出すると、新しい「議事録まとめ（開始日~最新会議日）」
 * ドキュメントを自動作成して以降の追記先を切り替える。
 *
 * 【NotebookLMについての注意】
 * NotebookLMにはソースを追加するための公開APIが存在しないため、
 * このスクリプトから自動追加することはできない。
 * 代わりに、ドキュメントを更新するたびに（特に月替わりで新規ドキュメントを
 * 作成したときは）NOTIFY_EMAIL宛にメールで通知するので、
 * 通知を見たら手動で【KB】社内会議議事録にソースを追加/更新すること。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 必要に応じて NOTIFY_EMAIL を通知を受け取りたいアドレスに変更する
 *    （空のままなら実行アカウント自身に通知される）
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月替わりで新しいドキュメントが作られた後は、実際に使われるIDは
// PropertiesService（CURRENT_DOC_ID_KEY）で管理される。
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// NotebookLM追加のリマインドメールを送る宛先。空文字なら実行アカウント宛。
const NOTIFY_EMAIL = '';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在の追記先ドキュメントIDを記録するPropertiesServiceのキー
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
  let currentDocId = getCurrentSummaryDocId();
  const transcriptFiles = findNewTranscriptFiles(processedIds, currentDocId);

  if (transcriptFiles.length === 0) {
    Logger.log('新しい文字起こしファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let summaryDoc = DocumentApp.openById(currentDocId);
  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());
  let currentYearMonth = latestMeetingDate ? formatYearMonth(latestMeetingDate) : null;
  const newlyCreatedDocs = [];
  const updatedDocIds = new Set();

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 月が変わっていたら、現在のドキュメントを確定して新しいドキュメントを作成する
    if (fileDate && currentYearMonth && formatYearMonth(fileDate) !== currentYearMonth) {
      finalizeDoc(summaryDoc, currentDocId, latestMeetingDate);

      const newDoc = createNewSummaryDoc(fileDate, currentDocId);
      currentDocId = newDoc.getId();
      summaryDoc = newDoc;
      latestMeetingDate = fileDate;
      currentYearMonth = formatYearMonth(fileDate);
      newlyCreatedDocs.push(newDoc.getName());
    }

    // 末尾に区切り線と内容を追記
    const body = summaryDoc.getBody();
    body.appendHorizontalRule();
    body.appendParagraph(content);
    updatedDocIds.add(currentDocId);

    // 処理済みとして記録
    processedIds.add(file.getId());

    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }
    if (!currentYearMonth && fileDate) {
      currentYearMonth = formatYearMonth(fileDate);
    }

    Logger.log(`追記完了: ${file.getName()} → ${summaryDoc.getName()}`);
  }

  finalizeDoc(summaryDoc, currentDocId, latestMeetingDate);

  saveCurrentSummaryDocId(currentDocId);
  saveProcessedIds(processedIds);

  if (updatedDocIds.size > 0) {
    notifyNotebookLmUpdate([...updatedDocIds], newlyCreatedDocs);
  }

  Logger.log('処理が完了しました。');
}

/**
 * ドキュメントを保存し、最新会議日でファイル名を更新する
 */
function finalizeDoc(doc, docId, latestMeetingDate) {
  doc.saveAndClose();
  if (latestMeetingDate) {
    updateSummaryDocTitle(docId, latestMeetingDate);
  }
}

/**
 * 月替わり用に新しい「議事録まとめ」ドキュメントを作成する
 * 元のドキュメントと同じフォルダに配置し、タイトルは
 * "議事録まとめ（{開始日}~{開始日})" とする（末尾はfinalizeDocで更新される）
 */
function createNewSummaryDoc(startDate, previousDocId) {
  const startDateStr = formatDate(startDate);
  const title = `議事録まとめ（${startDateStr}~${startDateStr})`;
  const newDoc = DocumentApp.create(title);

  // 元のドキュメントと同じフォルダに移動する
  const previousFile = DriveApp.getFileById(previousDocId);
  const parents = previousFile.getParents();
  if (parents.hasNext()) {
    const folder = parents.next();
    const newFile = DriveApp.getFileById(newDoc.getId());
    folder.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  Logger.log(`月替わりのため新規ドキュメントを作成しました: ${title}`);
  return newDoc;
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

  // "~日付)" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+\)/, `~${newDateStr})`);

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
 * Dateを "YYYY-MM" 形式の年月文字列に変換する（月の比較用）
 */
function formatYearMonth(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
}

/**
 * 現在の追記先「議事録まとめ」ドキュメントIDを取得する
 * 未設定の場合は初期値（SUMMARY_DOC_ID）を使用する
 */
function getCurrentSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(CURRENT_DOC_ID_KEY) || SUMMARY_DOC_ID;
}

/**
 * 現在の追記先「議事録まとめ」ドキュメントIDを保存する
 */
function saveCurrentSummaryDocId(docId) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(CURRENT_DOC_ID_KEY, docId);
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds, currentDocId) {
  const results = [];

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
 * NotebookLMへのソース追加/更新を促すメールを送信する
 * （NotebookLMには公開APIが無いため、自動追加はできない）
 */
function notifyNotebookLmUpdate(updatedDocIds, newlyCreatedDocNames) {
  const recipient = NOTIFY_EMAIL || Session.getActiveUser().getEmail();
  if (!recipient) {
    Logger.log('通知先メールアドレスが取得できなかったため、NotebookLM通知をスキップしました。');
    return;
  }

  const updatedTitles = updatedDocIds.map(id => DriveApp.getFileById(id).getName());
  const lines = [];

  if (newlyCreatedDocNames.length > 0) {
    lines.push('月替わりのため、以下の「議事録まとめ」ドキュメントを新規作成しました。');
    lines.push('NotebookLMの【KB】社内会議議事録に新しいソースとして手動で追加してください。');
    lines.push('');
    newlyCreatedDocNames.forEach(name => lines.push(`・${name}`));
    lines.push('');
  }

  lines.push('今回更新した「議事録まとめ」ドキュメント:');
  updatedTitles.forEach(title => lines.push(`・${title}`));
  lines.push('');
  lines.push('NotebookLMには公開APIが無いため、この更新は自動反映されません。');
  lines.push('【KB】社内会議議事録を開き、既存ソースの再同期（または新規ソースの追加）を行ってください。');

  MailApp.sendEmail({
    to: recipient,
    subject: '【要対応】議事録まとめ更新 - NotebookLMへのソース反映をお願いします',
    body: lines.join('\n'),
  });

  Logger.log(`NotebookLM反映のリマインドメールを送信しました: ${recipient}`);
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
