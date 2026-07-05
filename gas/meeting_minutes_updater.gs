/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 *
 * 月が変わったら、その月最初の会議日を開始日とする新しい
 * 「議事録まとめ（開始日~最新会議日）」ドキュメントを自動作成し、以降はそちらに追記する。
 *
 * 「議事録まとめ」を更新するたびに、NotebookLMの「【KB】社内会議議事録」への
 * ソース追加・同期を促すメールを送信する。
 * ※NotebookLMには2026年7月時点で外部から呼び出せる公開APIが無いため、
 *   Apps Scriptからソースを自動追加することはできない。そのため、この手順のみ手動対応が必要。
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
// 月替わりで新しいドキュメントが作られた後は、実際に使うIDは
// PropertiesService（ACTIVE_DOC_KEY）側で管理される。
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 現在アクティブな「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
const ACTIVE_DOC_KEY = 'activeSummaryDocId';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 通知メール文面に表示するNotebookLMのノートブック名
const NOTEBOOKLM_NAME = '【KB】社内会議議事録';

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

  // 作成日順にソート（古い順）。月替わり判定を古い順に正しく行うために必要。
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  const updatedDocIds = new Set();

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    const docId = getOrCreateActiveSummaryDocId(fileDate);
    const summaryDoc = DocumentApp.openById(docId);
    const body = summaryDoc.getBody();

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);
    summaryDoc.saveAndClose();

    if (fileDate) {
      updateDocTitleLatestDate(docId, fileDate);
    }

    updatedDocIds.add(docId);
    processedIds.add(file.getId());

    Logger.log(`追記完了: ${file.getName()} → ${DriveApp.getFileById(docId).getName()}`);
  }

  saveProcessedIds(processedIds);

  // 更新のあったドキュメントごとに、NotebookLMへの追加・同期を促すメールを送信する
  updatedDocIds.forEach(notifyNotebookLMSync);

  Logger.log('処理が完了しました。');
}

/**
 * アクティブな「議事録まとめ」ドキュメントIDを返す。
 * 会議日が、現在アクティブなドキュメントが対象としている月と異なる場合は、
 * その会議日を開始日とする新しい月次ドキュメントを作成してアクティブに切り替える。
 */
function getOrCreateActiveSummaryDocId(fileDate) {
  const props = PropertiesService.getScriptProperties();
  const activeId = props.getProperty(ACTIVE_DOC_KEY) || SUMMARY_DOC_ID;

  if (!fileDate) {
    props.setProperty(ACTIVE_DOC_KEY, activeId);
    return activeId;
  }

  const activeTitle = DriveApp.getFileById(activeId).getName();
  const referenceDate = extractCurrentLatestDate(activeTitle) || extractStartDate(activeTitle);

  const isNewMonth = referenceDate &&
    (fileDate.getFullYear() !== referenceDate.getFullYear() ||
     fileDate.getMonth() !== referenceDate.getMonth());

  if (isNewMonth) {
    const newId = createMonthlySummaryDoc(activeId, fileDate);
    props.setProperty(ACTIVE_DOC_KEY, newId);
    return newId;
  }

  props.setProperty(ACTIVE_DOC_KEY, activeId);
  return activeId;
}

/**
 * 月替わり用の新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する。
 * 新しいドキュメントは、直前の「議事録まとめ」ドキュメントと同じフォルダに配置する。
 */
function createMonthlySummaryDoc(previousDocId, startDate) {
  const dateStr = formatDate(startDate);
  const title = `議事録まとめ（${dateStr}~${dateStr}）`;

  const newDoc = DocumentApp.create(title);
  const newFile = DriveApp.getFileById(newDoc.getId());

  const previousFile = DriveApp.getFileById(previousDocId);
  const parents = previousFile.getParents();
  if (parents.hasNext()) {
    const folder = parents.next();
    folder.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  Logger.log(`月が変わったため新しいドキュメントを作成しました: ${title}`);
  return newFile.getId();
}

/**
 * 議事録まとめのファイル名から現在の最新会議日を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → Date(2026,4,11)
 */
function extractCurrentLatestDate(title) {
  const match = title.match(/~(\d{4})\/(\d{1,2})\/(\d{1,2})/);
  if (match) {
    return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
  }
  return null;
}

/**
 * 議事録まとめのファイル名から開始日（括弧内の最初の日付）を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → Date(2025,4,19)
 */
function extractStartDate(title) {
  const match = title.match(/[（(](\d{4})\/(\d{1,2})\/(\d{1,2})/);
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
function updateDocTitleLatestDate(docId, latestDate) {
  const file = DriveApp.getFileById(docId);
  const currentTitle = file.getName();
  const newDateStr = formatDate(latestDate);

  // "~日付)" または "~日付）" の部分を、閉じ括弧の種類を保ったまま置換する
  const newTitle = currentTitle.replace(/~[^)）]*([)）])/, `~${newDateStr}$1`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * Dateを YYYY/MM/DD 形式の文字列に変換する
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
      if (!processedIds.has(file.getId()) && file.getId() !== SUMMARY_DOC_ID) {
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
 * 「議事録まとめ」の更新をNotebookLMに反映してもらうよう、スクリプト実行者にメールで通知する。
 * NotebookLMには公開APIが無く、Apps Scriptからソースの追加・同期を自動化できないための代替手段。
 */
function notifyNotebookLMSync(docId) {
  const file = DriveApp.getFileById(docId);
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    Logger.log('通知先メールアドレスを取得できませんでした。');
    return;
  }

  const subject = `[議事録まとめ更新] NotebookLM「${NOTEBOOKLM_NAME}」への反映をお願いします`;
  const body = [
    `「${file.getName()}」を更新しました。`,
    `NotebookLMの「${NOTEBOOKLM_NAME}」ノートブックに、このドキュメントをソースとして追加（または既存ソースの同期）してください。`,
    '',
    `ドキュメントURL: ${file.getUrl()}`,
    '',
    '※NotebookLMには現時点で公開APIが無いため、この手順は自動化できません。',
  ].join('\n');

  MailApp.sendEmail(email, subject, body);
  Logger.log(`NotebookLM反映依頼メールを送信しました: ${file.getName()}`);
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
