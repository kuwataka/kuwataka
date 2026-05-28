/**
 * 会議文字起こし自動まとめスクリプト
 *
 * Google MeetのGeminiメモファイルがDriveに追加されたとき、
 * 「議事録まとめ」ドキュメントの末尾にその内容（メモ部分のみ）を追記し、
 * ファイル名の最新会議日を更新する。
 *
 * 【セットアップ手順】
 * 1. Google Apps Script (script.google.com) で新しいプロジェクトを作成
 * 2. このファイルの内容を貼り付ける
 * 3. 「実行 > initializeProcessedIds を実行」で処理済みファイルを初期登録
 * 4. 「実行 > checkNewMeetingTranscripts を実行」でテスト
 * 5. トリガーを設定: 「時間主導型」>「時間ベースのタイマー」>「1時間おき」
 */

// ========== 設定 ==========

// 現在の「議事録まとめ」ドキュメントID
// （URLの /d/ と /edit の間の文字列）
const SUMMARY_DOC_ID = '1hkLpzZUfNMCVEJfx-2ixxqSS57T0CHKKWa_zla1mnM0';

// 処理済みファイルIDを記録するPropertiesServiceのキー
const PROCESSED_KEY = 'processedTranscriptIds';

// 検索対象のファイルタイトルパターン（部分一致）
const TRANSCRIPT_PATTERNS = [
  'Gemini によるメモ',
  'Gemini によるノート',
];

// ファイルタイトルから会議日を抽出する正規表現パターン
// 例: "ノウハウバンク社内 - 2026/05/25 10:00 JST - Gemini によるメモ"
const DATE_PATTERNS = [
  /(\d{4})\/(\d{2})\/(\d{2})/,       // 2026/05/11
  /(\d{4})-(\d{2})-(\d{2})/,         // 2026-05-11
  /(\d{4})年(\d{1,2})月(\d{1,2})日/, // 2026年5月11日
];

// 文字起こしセクションの区切りマーカー（これ以降は除外）
const TRANSCRIPT_MARKERS = [
  '文字起こし',
  '🔊',
];

// すでに議事録まとめに取り込み済みのファイルID（初期値）
const INITIALLY_PROCESSED_IDS = [
  '1puqiMn_V7-oJPsVUIqpHJJZSrRbuz-oz9gyMXeVKDm4', // エンライト&ノウハウバンク - 2026/05/13
  '13Z8i0YtsQCxAWxxoYKJHnGK-wUbPycp5DivKlwgWcbE', // ノウハウバンク社内 - 2026/05/18
  '1gV4Od810GyqazHTN2OvcQDgbFKZJznxoYLWboQUF3AU', // ノウハウバンク社内 - 2026/05/25
  '1IqyRO1GaQM_ypvjuUATDh7etTxX5m7_wy1AjNh_1dTI', // エンライト&ノウハウバンク - 2026/05/27
];

const SEPARATOR = '━'.repeat(80);

// =========================================

/**
 * 初回セットアップ: 処理済みIDを初期登録する
 * スクリプトを初めて設定する際に一度だけ実行する
 */
function initializeProcessedIds() {
  const props = PropertiesService.getScriptProperties();
  const existing = props.getProperty(PROCESSED_KEY);
  const ids = existing ? new Set(JSON.parse(existing)) : new Set();

  for (const id of INITIALLY_PROCESSED_IDS) {
    ids.add(id);
  }

  props.setProperty(PROCESSED_KEY, JSON.stringify([...ids]));
  Logger.log(`初期化完了。処理済みID数: ${ids.size}`);
}

/**
 * メインエントリポイント: 新しいGeminiメモファイルをチェックして処理する
 */
function checkNewMeetingTranscripts() {
  const processedIds = getProcessedIds();
  const transcriptFiles = findNewTranscriptFiles(processedIds);

  if (transcriptFiles.length === 0) {
    Logger.log('新しいGeminiメモファイルは見つかりませんでした。');
    return;
  }

  // 作成日順にソート（古い順）
  transcriptFiles.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  const summaryDoc = DocumentApp.openById(SUMMARY_DOC_ID);
  const body = summaryDoc.getBody();
  let latestMeetingDate = extractCurrentLatestDate(summaryDoc.getName());

  for (const file of transcriptFiles) {
    Logger.log(`処理開始: ${file.getName()}`);

    const fileDate = extractDateFromTitle(file.getName());
    const memoContent = extractMemoSection(file);

    if (!memoContent) {
      Logger.log(`メモ内容を取得できませんでした: ${file.getName()}`);
      continue;
    }

    const meetingLabel = buildMeetingLabel(file.getName(), fileDate);

    // 末尾に追記
    body.appendParagraph('');
    body.appendParagraph(SEPARATOR);
    body.appendParagraph('');
    body.appendParagraph(meetingLabel);
    body.appendParagraph('');
    body.appendParagraph(SEPARATOR);
    body.appendParagraph('');
    body.appendParagraph(memoContent);

    processedIds.add(file.getId());

    if (fileDate && (!latestMeetingDate || fileDate > latestMeetingDate)) {
      latestMeetingDate = fileDate;
    }

    Logger.log(`追記完了: ${file.getName()}`);
  }

  summaryDoc.saveAndClose();

  // ファイル名を更新
  if (latestMeetingDate) {
    updateSummaryDocTitle(latestMeetingDate);
  }

  saveProcessedIds(processedIds);
  Logger.log('全処理が完了しました。');
}

/**
 * Geminiメモファイルからメモ部分のみを抽出する
 * 「文字起こし」セクション以降は除外する
 */
function extractMemoSection(file) {
  try {
    const doc = DocumentApp.openById(file.getId());
    const body = doc.getBody();
    const fullText = body.getText();

    // 「文字起こし」マーカーより前の部分のみ取得
    let cutIndex = fullText.length;
    for (const marker of TRANSCRIPT_MARKERS) {
      const idx = fullText.indexOf(marker);
      if (idx !== -1 && idx < cutIndex) {
        cutIndex = idx;
      }
    }

    const memoText = fullText.substring(0, cutIndex).trim();

    // Geminiの評価リンク行やフィードバック行を除去
    return memoText
      .split('\n')
      .filter(line => !line.includes('qualtrics.com'))
      .filter(line => !line.includes('meet/answer'))
      .filter(line => !line.includes('この要約を評価する'))
      .filter(line => !line.includes('品質はいかがでしたか'))
      .filter(line => !line.includes('役に立った'))
      .filter(line => !line.trim().match(/^[🗒📝🔊📋]/)) // 絵文字セクションヘッダー除去
      .join('\n')
      .trim();
  } catch (e) {
    Logger.log(`ファイル読み取りエラー (${file.getName()}): ${e.message}`);
    return null;
  }
}

/**
 * ファイル名から会議名ラベルを構築する
 * 例: "ノウハウバンク社内 - 2026/05/25 10:00 JST - Gemini によるメモ"
 *   → "2026年5月25日 定例会議（ノウハウバンク社内）"
 */
function buildMeetingLabel(fileName, meetingDate) {
  // "- Gemini によるメモ" などの末尾を除去
  let label = fileName
    .replace(/\s*-\s*Gemini によるメモ.*$/, '')
    .replace(/\s*-\s*Gemini によるノート.*$/, '')
    .trim();

  // 日付部分を除去して会議名のみ取り出す
  const meetingName = label
    .replace(/\s*-\s*\d{4}\/\d{2}\/\d{2}.*$/, '')
    .replace(/\s*-\s*\d{4}-\d{2}-\d{2}.*$/, '')
    .trim();

  if (meetingDate) {
    const y = meetingDate.getFullYear();
    const m = meetingDate.getMonth() + 1;
    const d = meetingDate.getDate();
    return `${y}年${m}月${d}日 定例会議（${meetingName}）`;
  }

  return meetingName || fileName;
}

/**
 * 議事録まとめのファイル名から現在の最新日付を取得する
 * 例: "議事録まとめ（2025/5/19~2026/05/27）" → Date(2026,4,27)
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
      return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
    }
  }
  return null;
}

/**
 * 議事録まとめのタイトルを最新会議日で更新する
 */
function updateSummaryDocTitle(latestDate) {
  const file = DriveApp.getFileById(SUMMARY_DOC_ID);
  const currentTitle = file.getName();

  const year = latestDate.getFullYear();
  const month = String(latestDate.getMonth() + 1).padStart(2, '0');
  const day = String(latestDate.getDate()).padStart(2, '0');
  const newDateStr = `${year}/${month}/${day}`;

  // "~日付）" または "~日付)" の部分を置換
  const newTitle = currentTitle.replace(/~[\d/年月日-]+[）)）]/, `~${newDateStr}）`);

  if (newTitle !== currentTitle) {
    file.setName(newTitle);
    Logger.log(`ファイル名更新: "${currentTitle}" → "${newTitle}"`);
  } else {
    Logger.log(`ファイル名変更なし（最新日付は既に反映済み）: ${currentTitle}`);
  }
}

/**
 * 未処理の文字起こしファイルを検索する
 */
function findNewTranscriptFiles(processedIds) {
  const results = [];
  const seen = new Set();

  for (const pattern of TRANSCRIPT_PATTERNS) {
    const query = `title contains '${pattern}' and mimeType = 'application/vnd.google-apps.document'`;
    const files = DriveApp.searchFiles(query);

    while (files.hasNext()) {
      const file = files.next();
      const id = file.getId();
      if (!processedIds.has(id) && id !== SUMMARY_DOC_ID && !seen.has(id)) {
        results.push(file);
        seen.add(id);
      }
    }
  }

  return results;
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
