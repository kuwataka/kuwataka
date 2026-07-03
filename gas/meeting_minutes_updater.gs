/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google Meetの文字起こしファイル（Gemini メモ）がDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容を追記し、
 * ファイル名の最新会議日を更新する。
 * 会議日の月が変わったら、新しい「議事録まとめ」ドキュメントを自動作成する。
 *
 * NotebookLMには外部から操作できる公開APIが無いため、ソースの追加は自動化できない。
 * ドキュメントを更新・新規作成した際はメールで通知するので、
 * 通知を受け取ったら手動でNotebookLMの【KB】社内会議議事録にソースとして追加（または再同期）すること。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. SUMMARY_DOC_ID を「議事録まとめ」ドキュメントのIDに変更する
 * 4. 必要であれば NOTIFY_EMAIL を通知を受け取りたいメールアドレスに変更する（空ならスクリプト実行者宛）
 * 5. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 6. トリガーを設定: 「時間主導型」> 「時間ベースのタイマー」> 「1時間おき」
 */

// ========== 設定 ==========

// 「議事録まとめ」ドキュメントの初期ID（URLの /d/ と /edit の間の文字列）
// 月が変わって新規ドキュメントが作成されると、以後は PropertiesService 側のIDが優先される
const SUMMARY_DOC_ID = '1bh_KLkifsF8eyDMVB1vD2BwmKzJQwqfgYAvgr4UUSoE';

// 現在使用中の「議事録まとめ」ドキュメントIDを記録するPropertiesServiceのキー
const CURRENT_DOC_ID_KEY = 'currentSummaryDocId';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 更新・作成の通知を送るメールアドレス（空文字ならスクリプト実行者のアドレスを使う）
const NOTIFY_EMAIL = '';

// 「議事録まとめ」ドキュメントのタイトル接頭辞
const DOC_TITLE_PREFIX = '議事録まとめ（';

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

  // 会議日順にソート（古い順）。日付が取得できない場合は作成日を使う
  transcriptFiles.sort((a, b) => {
    const dateA = extractDateFromTitle(a.getName()) || a.getDateCreated();
    const dateB = extractDateFromTitle(b.getName()) || b.getDateCreated();
    return dateA - dateB;
  });

  let currentDocId = getCurrentSummaryDocId();
  let currentDoc = DocumentApp.openById(currentDocId);
  let currentBody = currentDoc.getBody();
  let latestMeetingDate = extractCurrentLatestDate(currentDoc.getName());

  // 通知用に、今回の実行で更新・作成したドキュメントを記録する
  const touchedDocs = [];
  let currentDocTouched = false;

  for (const file of transcriptFiles) {
    const fileDate = extractDateFromTitle(file.getName()) || file.getDateCreated();
    const content = getDocumentContent(file);

    if (!content) {
      Logger.log(`内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    // 会議の月が現在のドキュメントの最新会議月と異なる場合は、新規ドキュメントを作成する
    if (latestMeetingDate && isDifferentMonth(fileDate, latestMeetingDate) && fileDate > latestMeetingDate) {
      finalizeDoc(currentDoc, latestMeetingDate);
      if (currentDocTouched) {
        touchedDocs.push({ id: currentDoc.getId(), title: currentDoc.getName(), created: false });
      }

      const newDoc = createNewSummaryDoc(currentDoc, fileDate);
      currentDoc = newDoc;
      currentBody = newDoc.getBody();
      latestMeetingDate = fileDate;
      setCurrentSummaryDocId(newDoc.getId());
      currentDocTouched = false;
    }

    appendToDoc(currentBody, content);
    currentDocTouched = true;
    processedIds.add(file.getId());

    if (!latestMeetingDate || fileDate > latestMeetingDate) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()} → ${currentDoc.getName()}`);
  }

  finalizeDoc(currentDoc, latestMeetingDate);
  if (currentDocTouched) {
    touchedDocs.push({ id: currentDoc.getId(), title: currentDoc.getName(), created: currentDoc.getId() !== currentDocId });
  }

  saveProcessedIds(processedIds);

  if (touchedDocs.length > 0) {
    notifyDocsUpdated(touchedDocs);
  }

  Logger.log('処理が完了しました。');
}

/**
 * 本文の末尾に区切り線と内容を追記する
 */
function appendToDoc(body, content) {
  body.appendHorizontalRule();
  body.appendParagraph(content);
}

/**
 * ドキュメントを保存し、最新会議日でタイトルを更新する
 */
function finalizeDoc(doc, latestDate) {
  doc.saveAndClose();
  if (latestDate) {
    updateDocTitleWithLatestDate(doc.getId(), latestDate);
  }
}

/**
 * 月をまたいだ新しい「議事録まとめ」ドキュメントを作成する
 * タイトル例: 議事録まとめ（2026/06/01~2026/06/01)
 */
function createNewSummaryDoc(previousDoc, meetingDate) {
  const dateStr = formatDate(meetingDate);
  const title = `${DOC_TITLE_PREFIX}${dateStr}~${dateStr})`;
  const newDoc = DocumentApp.create(title);

  // 元のドキュメントと同じフォルダに配置する
  const newFile = DriveApp.getFileById(newDoc.getId());
  const parents = DriveApp.getFileById(previousDoc.getId()).getParents();
  if (parents.hasNext()) {
    const parent = parents.next();
    parent.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  }

  Logger.log(`新規ドキュメント作成: "${title}"`);
  return newDoc;
}

/**
 * 現在使用中の「議事録まとめ」ドキュメントIDを取得する
 * PropertiesServiceに記録が無ければ初期値(SUMMARY_DOC_ID)を使う
 */
function getCurrentSummaryDocId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(CURRENT_DOC_ID_KEY) || SUMMARY_DOC_ID;
}

/**
 * 現在使用中の「議事録まとめ」ドキュメントIDを更新する
 */
function setCurrentSummaryDocId(docId) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(CURRENT_DOC_ID_KEY, docId);
}

/**
 * 2つの日付が年月まで含めて異なるかどうかを判定する
 */
function isDifferentMonth(dateA, dateB) {
  return dateA.getFullYear() !== dateB.getFullYear() || dateA.getMonth() !== dateB.getMonth();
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
 * 日付を YYYY/MM/DD 形式の文字列にフォーマットする
 */
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}/${month}/${day}`;
}

/**
 * 指定したドキュメントのタイトルを最新会議日で更新する
 * 例: "議事録まとめ（2025/5/19~2026/05/11)" → "議事録まとめ（2025/5/19~2026/05/18)"
 */
function updateDocTitleWithLatestDate(docId, latestDate) {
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
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds) {
  const results = [];

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      // 「議事録まとめ」ドキュメント自身は対象から除外する
      if (!processedIds.has(file.getId()) && file.getName().indexOf(DOC_TITLE_PREFIX) !== 0) {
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
 * 更新・作成したドキュメントについて、NotebookLMへの手動追加を促すメールを送る
 * NotebookLMには外部操作用の公開APIが無いため、ソース追加はここでは自動化できない
 */
function notifyDocsUpdated(touchedDocs) {
  const recipient = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
  if (!recipient) {
    Logger.log('通知先メールアドレスが取得できなかったため、メール通知をスキップしました。');
    return;
  }

  const lines = touchedDocs.map(d => {
    const url = `https://docs.google.com/document/d/${d.id}/edit`;
    const label = d.created ? '【新規作成】' : '【更新】';
    return `${label}${d.title}\n${url}`;
  });

  const subject = '【議事録まとめ】ドキュメントが更新されました（NotebookLM反映要）';
  const body =
    '以下の「議事録まとめ」ドキュメントを更新しました。\n\n' +
    lines.join('\n\n') +
    '\n\nNotebookLMには公開APIが無く自動反映できないため、' +
    'NotebookLMの【KB】社内会議議事録を開き、上記ドキュメントをソースとして' +
    '追加（新規作成の場合）または再同期（更新の場合）してください。';

  try {
    MailApp.sendEmail(recipient, subject, body);
    Logger.log(`通知メールを送信しました: ${recipient}`);
  } catch (e) {
    Logger.log(`通知メール送信エラー: ${e.message}`);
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
