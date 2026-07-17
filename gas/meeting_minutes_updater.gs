/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 月が変わったら新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを新規作成する。
 *
 * 【NotebookLMについて】
 * NotebookLMにはソースを自動追加できる公開APIが無いため、Apps Scriptから
 * 直接ソースを追加することはできない。そのため、議事録まとめドキュメントを
 * 更新したタイミングでメール通知を送り、【KB】社内会議議事録への手動追加を促す。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 必要であれば NOTIFY_EMAIL に通知先メールアドレスを設定する（未設定ならスクリプト実行者宛）
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月をまたいで新規ドキュメントが作成された後は、実際に使われるIDは
// PropertiesService（CURRENT_SUMMARY_DOC_ID_KEY）で管理される。
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// NotebookLM追加を促す通知の送信先。空の場合はスクリプト実行者に送信する。
const NOTIFY_EMAIL = '';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 現在使用中の「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
const CURRENT_SUMMARY_DOC_ID_KEY = 'currentSummaryDocId';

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

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName());
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    const summaryDocId = getOrCreateSummaryDocId(fileDate);
    const summaryDoc = DocumentApp.openById(summaryDocId);
    const body = summaryDoc.getBody();

    // 末尾に区切り線と内容を追記
    body.appendHorizontalRule();
    body.appendParagraph(content);
    summaryDoc.saveAndClose();

    if (fileDate) {
      updateSummaryDocTitle(summaryDocId, fileDate);
    }

    notifyNotebookLMUpdate(summaryDocId);

    // 処理済みとして記録
    processedIds.add(file.getId());

    Logger.log(`追記完了: ${file.getName()} → ${DriveApp.getFileById(summaryDocId).getName()}`);
  }

  saveProcessedIds(processedIds);
  Logger.log('処理が完了しました。');
}

/**
 * 会議日に応じて使用すべき「議事録まとめ」ドキュメントIDを返す。
 * 現在のドキュメントの対象期間と会議日の月が異なる場合は新規ドキュメントを作成する。
 */
function getOrCreateSummaryDocId(meetingDate) {
  const props = PropertiesService.getScriptProperties();
  const currentId = props.getProperty(CURRENT_SUMMARY_DOC_ID_KEY) || SUMMARY_DOC_ID;

  if (!meetingDate) {
    return currentId;
  }

  const currentFile = DriveApp.getFileById(currentId);
  const period = extractPeriodFromTitle(currentFile.getName());

  // タイトルを解析できない、または同じ月であれば既存ドキュメントを使い続ける
  if (!period || isSameMonth(period.end, meetingDate)) {
    return currentId;
  }

  return createNewSummaryDoc(currentFile, meetingDate);
}

function isSameMonth(a, b) {
  return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth();
}

/**
 * タイトルから対象期間（開始日・終了日=最新会議日）を抽出する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → { start: Date(2025,4,19), end: Date(2026,4,11) }
 * 全角括弧（） / 半角括弧() のどちらにも対応する。
 */
function extractPeriodFromTitle(title) {
  const match = title.match(/[（(]([^~]+)~([^)）]+)[)）]/);
  if (!match) return null;

  const start = parseFlexibleDate(match[1]);
  const end = parseFlexibleDate(match[2]);
  if (!start || !end) return null;

  return { start, end };
}

function parseFlexibleDate(str) {
  for (const pattern of DATE_PATTERNS) {
    const match = str.match(pattern);
    if (match) {
      return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
    }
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
 * 月が変わったときに新しい「議事録まとめ（開始日~最新会議日）」ドキュメントを作成する。
 * 元のドキュメントと同じフォルダに配置し、以後はそちらを使用する。
 */
function createNewSummaryDoc(oldFile, meetingDate) {
  const newTitle = buildSummaryTitle(meetingDate, meetingDate);
  const newDoc = DocumentApp.create(newTitle);
  const newFile = DriveApp.getFileById(newDoc.getId());

  const parents = oldFile.getParents();
  if (parents.hasNext()) {
    const parent = parents.next();
    parent.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  PropertiesService.getScriptProperties().setProperty(CURRENT_SUMMARY_DOC_ID_KEY, newFile.getId());
  Logger.log(`月が変わったため新規ドキュメントを作成しました: ${newTitle}`);
  return newFile.getId();
}

function buildSummaryTitle(startDate, endDate) {
  const fmt = (d) => `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')}`;
  return `議事録まとめ（${fmt(startDate)}~${fmt(endDate)}）`;
}

/**
 * 議事録まとめのタイトルを最新会議日で更新する
 * 例: "議事録まとめ（2025/5/19~2026/05/11）" → "議事録まとめ（2025/5/19~2026/05/18）"
 */
function updateSummaryDocTitle(docId, latestDate) {
  const file = DriveApp.getFileById(docId);
  const currentTitle = file.getName();
  const period = extractPeriodFromTitle(currentTitle);
  const startDate = period ? period.start : latestDate;

  const newTitle = buildSummaryTitle(startDate, latestDate);
  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  }
}

/**
 * NotebookLMには自動でソースを追加するAPIが無いため、
 * 手動での追加を促すメール通知を送る。
 */
function notifyNotebookLMUpdate(docId) {
  const email = NOTIFY_EMAIL || Session.getActiveUser().getEmail();
  if (!email) return;

  const file = DriveApp.getFileById(docId);
  const title = file.getName();
  const url = `https://docs.google.com/document/d/${docId}/edit`;

  const subject = `【要対応】NotebookLMソース更新: ${title}`;
  const body = [
    '議事録まとめドキュメントを更新しました。',
    '',
    `ドキュメント: ${title}`,
    `URL: ${url}`,
    '',
    'NotebookLMにはソースを自動追加するAPIが無いため、',
    '【KB】社内会議議事録ノートブックに上記ドキュメントを手動でソースとして追加（既存ソースがあれば再同期）してください。',
  ].join('\n');

  try {
    MailApp.sendEmail(email, subject, body);
  } catch (e) {
    Logger.log(`NotebookLM通知メールの送信に失敗しました: ${e.message}`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds) {
  const results = [];
  const currentSummaryDocId = PropertiesService.getScriptProperties().getProperty(CURRENT_SUMMARY_DOC_ID_KEY) || SUMMARY_DOC_ID;

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      if (!processedIds.has(file.getId()) && file.getId() !== currentSummaryDocId) {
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
