// ===== 設定 =====
var FOLDER_ID = '19bU-mQhEDK_WT2-S2LSv6En_t6egqfKM';
var SHEET_NAME = 'ファイル一覧';
var VIDEO_SHEET_NAME = '全動画2/25';
var VIDEO_NORMALIZED_SHEET_NAME = '全動画 正規化';
var VIDEO_CATEGORY_COL = 3;  // C列（カテゴリ）
var VIDEO_TITLE_COL = 9;     // I列（タイトル）
var MATCH_SHEET_NAME = 'マッチング結果';
var UNMATCHED_SHEET_NAME = '文字起こし候補';
var NOTRANSCRIPT_SHEET_NAME = '未文字起こし動画';
var REVIEW_SHEET_NAME = '要確認';
var MATCH_THRESHOLD = 0.70;       // 旧閾値（後方互換のため残す）
var MATCH_THRESHOLD_SHORT = 0.55;
var SHORT_TITLE_LENGTH = 10;

// --- 信頼度閾値（合算スコアに対して） ---
var CONF_HIGH   = 0.80;  // HIGH: 自動確定
var CONF_MEDIUM = 0.50;  // MEDIUM: 要確認（0.50〜0.80）
                         // LOW: 0.50 未満

// --- アルゴリズム重み（合計 1.0） ---
var W_BIGRAM  = 0.30;
var W_TRIGRAM = 0.20;
var W_TOKEN   = 0.25;
var W_LCS     = 0.25;

// --- ストップワード ---
var STOPWORDS = [
  'の','が','を','に','は','で','と','も','や','へ','から','まで',
  'より','だ','です','ます','こと','もの','ため','よう',
  'これ','それ','あれ','この','その','あの'
];
// ================

/** スプレッドシートを開いたときにメニューを追加 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📁 ドライブ抽出')
    .addItem('① ドライブからタイトル抽出', 'extractNumberedFoldersAndContents')
    .addSeparator()
    .addItem('② 全動画リスト正規化', 'normalizeVideoList')
    .addSeparator()
    .addItem('③ マッチング実行', 'runFuzzyMatch')
    .addToUi();
}

// ============================================================
// ① ドライブからタイトル抽出
// ============================================================

/**
 * ファイル名から不要部分を除去
 *   先頭: 数字5桁 + アンダーバー（例: "00235_"）
 *   末尾: アンダーバー + ASCII文字列 + .txt（例: "_structuring_2.txt"）
 *         または単独の .txt
 */
function cleanTitle(name) {
  return name
    .replace(/^\d{5}_/, '')               // 先頭 "00235_" を除去
    .replace(/_[a-zA-Z0-9_]+\.txt$/i, '') // 末尾 "_structuring_2.txt" を除去
    .replace(/\.txt$/i, '');              // 残った ".txt" も除去
}

function extractNumberedFoldersAndContents() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  } else {
    sheet.clearContents();
  }

  // 列構成: タイトル / 正規化タイトル / 種別 / 親フォルダ（数字） / フォルダパス / URL / 最終更新
  sheet.appendRow(['タイトル', '正規化タイトル', '種別', '親フォルダ（数字）', 'フォルダパス', 'URL', '最終更新']);

  var rootFolder = DriveApp.getFolderById(FOLDER_ID);
  var rows = [];

  var subs = rootFolder.getFolders();
  while (subs.hasNext()) {
    var sub = subs.next();
    if (/^\d/.test(sub.getName())) {
      var label = cleanTitle(sub.getName());
      rows.push([
        label,
        normalize(label),
        'フォルダ',
        label,
        label,
        sub.getUrl(),
        Utilities.formatDate(sub.getLastUpdated(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
      ]);
      collectAllItems(sub, label, label, rows);
    }
  }

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, 7).setValues(rows);
  }

  SpreadsheetApp.getUi().alert('✅ 完了: ' + rows.length + ' 件を「' + SHEET_NAME + '」シートに出力しました。');
}

function collectAllItems(folder, rootLabel, path, rows) {
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    var title = cleanTitle(f.getName());
    rows.push([
      title,
      normalize(title),
      'ファイル',
      rootLabel,
      path,
      f.getUrl(),
      Utilities.formatDate(f.getLastUpdated(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
    ]);
  }

  var subs = folder.getFolders();
  while (subs.hasNext()) {
    var sub = subs.next();
    var cleanName = cleanTitle(sub.getName());
    var subPath = path + '/' + cleanName;
    rows.push([
      cleanName,
      normalize(cleanName),
      'フォルダ',
      rootLabel,
      subPath,
      sub.getUrl(),
      Utilities.formatDate(sub.getLastUpdated(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
    ]);
    collectAllItems(sub, rootLabel, subPath, rows);
  }
}

// ============================================================
// ② 全動画リスト正規化
// ============================================================

/**
 * 全動画2/25 シートのタイトルを同じ normalize() で正規化し
 * 「全動画 正規化」シートに出力する
 */
function normalizeVideoList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var videoSheet = ss.getSheetByName(VIDEO_SHEET_NAME);
  if (!videoSheet) {
    SpreadsheetApp.getUi().alert('「' + VIDEO_SHEET_NAME + '」シートが見つかりません。');
    return;
  }

  var normSheet = ss.getSheetByName(VIDEO_NORMALIZED_SHEET_NAME);
  if (!normSheet) {
    normSheet = ss.insertSheet(VIDEO_NORMALIZED_SHEET_NAME);
  } else {
    normSheet.clearContents();
  }

  var videoData = videoSheet.getDataRange().getValues();
  var headers = videoData[0];

  // 列構成: 元タイトル / 正規化タイトル / colA / colC / colL / colM / colN / colO
  normSheet.appendRow([
    headers[VIDEO_TITLE_COL - 1], '正規化タイトル',
    headers[0], headers[2],
    headers[11], headers[12], headers[13], headers[14]
  ]);

  var rows = [];
  for (var v = 1; v < videoData.length; v++) {
    var title = String(videoData[v][VIDEO_TITLE_COL - 1]).trim();
    if (!title) continue;
    rows.push([
      title,
      normalize(title),
      videoData[v][0],
      videoData[v][2],
      videoData[v][11],
      videoData[v][12],
      videoData[v][13],
      videoData[v][14]
    ]);
  }

  if (rows.length > 0) {
    normSheet.getRange(2, 1, rows.length, 8).setValues(rows);
  }

  SpreadsheetApp.getUi().alert('✅ 完了: ' + rows.length + ' 件を「' + VIDEO_NORMALIZED_SHEET_NAME + '」シートに出力しました。');
}

// ============================================================
// ③ マッチング実行
// ============================================================

function runFuzzyMatch() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var fileSheet = ss.getSheetByName(SHEET_NAME);
  var normVideoSheet = ss.getSheetByName(VIDEO_NORMALIZED_SHEET_NAME);

  if (!fileSheet) {
    SpreadsheetApp.getUi().alert('先に①でタイトルを抽出してください。');
    return;
  }
  if (!normVideoSheet) {
    SpreadsheetApp.getUi().alert('先に②で全動画リストを正規化してください。');
    return;
  }

  // --- 全動画 正規化シートから読み込み ---
  var normVideoData = normVideoSheet.getDataRange().getValues();
  var videos = [];
  for (var v = 1; v < normVideoData.length; v++) {
    var title = String(normVideoData[v][0]).trim();
    if (!title) continue;
    videos.push({
      title: title,
      normalizedTitle: String(normVideoData[v][1]).trim(),
      colA: normVideoData[v][2],
      colC: normVideoData[v][3],
      colL: normVideoData[v][4],
      colM: normVideoData[v][5],
      colN: normVideoData[v][6],
      colO: normVideoData[v][7]
    });
  }

  var videoTitles = videos.map(function(v) { return normalizeForMatch(v.title); });

  // --- ファイル一覧シートを取得 ---
  var fileData = fileSheet.getDataRange().getValues();

  // --- マッチング結果シートを準備 ---
  var matchSheet = ss.getSheetByName(MATCH_SHEET_NAME);
  if (!matchSheet) {
    matchSheet = ss.insertSheet(MATCH_SHEET_NAME);
  } else {
    matchSheet.clearContents();
  }
  matchSheet.appendRow([
    'ドライブタイトル', '正規化（ドライブ）', '種別', '親フォルダ（数字）', 'URL',
    '候補タイトル（全動画）', '正規化（全動画）',
    '合算スコア', '信頼度',
    'Bi', 'Tri', 'Tok', 'LCS'
  ]);

  // --- 要確認シートを準備（新設） ---
  var reviewSheet = ss.getSheetByName(REVIEW_SHEET_NAME);
  if (!reviewSheet) {
    reviewSheet = ss.insertSheet(REVIEW_SHEET_NAME);
  } else {
    reviewSheet.clearContents();
  }
  reviewSheet.appendRow([
    'ドライブタイトル', '正規化（ドライブ）', '種別', '親フォルダ（数字）', 'URL',
    '候補タイトル（全動画）', '正規化（全動画）',
    '合算スコア', '信頼度',
    'Bi', 'Tri', 'Tok', 'LCS',
    '判定（○/×）', 'メモ'
  ]);

  // --- 文字起こし候補シートを準備 ---
  var unmatchedSheet = ss.getSheetByName(UNMATCHED_SHEET_NAME);
  if (!unmatchedSheet) {
    unmatchedSheet = ss.insertSheet(UNMATCHED_SHEET_NAME);
  } else {
    unmatchedSheet.clearContents();
  }
  unmatchedSheet.appendRow([
    'ドライブタイトル', '正規化（ドライブ）', '種別', '親フォルダ（数字）', 'URL',
    '最近傍候補（参考）', '正規化（全動画）',
    '合算スコア（参考）', '信頼度',
    'Bi', 'Tri', 'Tok', 'LCS'
  ]);

  // 動画インデックスごとに「マッチ済みかどうか」を記録するフラグ（HIGHのみ立てる）
  var videoMatched = new Array(videos.length).fill(false);

  var resultRows = [];
  var reviewRows = [];
  var unmatchedRows = [];

  for (var i = 1; i < fileData.length; i++) {
    var driveTitle = String(fileData[i][0]).trim();
    if (!driveTitle) continue;

    var normalizedDrive = String(fileData[i][1]).trim() || normalize(driveTitle);
    var matchDrive = normalizeForMatch(driveTitle);
    var best = findBestMatch(matchDrive, videoTitles);

    var s = best.score;
    var b = best.breakdown || { bigram: 0, trigram: 0, token: 0, lcs: 0 };
    var conf = s >= CONF_HIGH ? 'HIGH' : (s >= CONF_MEDIUM ? 'MEDIUM' : 'LOW');

    var normalizedVideo = best.index >= 0 ? videos[best.index].normalizedTitle : '';
    var bestOriginalTitle = best.index >= 0 ? videos[best.index].title : best.title;

    var row = [
      driveTitle, normalizedDrive,
      fileData[i][2], fileData[i][3], fileData[i][5],
      bestOriginalTitle, normalizedVideo,
      Math.round(s * 100) + '%', conf,
      Math.round(b.bigram * 100) + '%',
      Math.round(b.trigram * 100) + '%',
      Math.round(b.token * 100) + '%',
      Math.round(b.lcs * 100) + '%'
    ];

    if (s >= CONF_HIGH) {
      resultRows.push(row);
      if (best.index >= 0) videoMatched[best.index] = true;
    } else if (s >= CONF_MEDIUM) {
      // MEDIUMは要確認へ。videoMatchedは立てない（未文字起こし側にも残す）
      reviewRows.push(row.concat(['', '']));
    } else {
      unmatchedRows.push(row);
    }
  }

  // 未文字起こし動画シートを準備・書き出し（HIGHでマッチした動画のみ除外）
  var notranscriptSheet = ss.getSheetByName(NOTRANSCRIPT_SHEET_NAME);
  if (!notranscriptSheet) {
    notranscriptSheet = ss.insertSheet(NOTRANSCRIPT_SHEET_NAME);
  } else {
    notranscriptSheet.clearContents();
  }
  notranscriptSheet.appendRow([
    normVideoData[0][2], normVideoData[0][3], normVideoData[0][0], '正規化タイトル',
    normVideoData[0][4], normVideoData[0][5], normVideoData[0][6], normVideoData[0][7]
  ]);

  var notranscriptRows = [];
  for (var t = 0; t < videos.length; t++) {
    if (!videoMatched[t]) {
      notranscriptRows.push([
        videos[t].colA, videos[t].colC, videos[t].title, videos[t].normalizedTitle,
        videos[t].colL, videos[t].colM, videos[t].colN, videos[t].colO
      ]);
    }
  }
  if (notranscriptRows.length > 0) {
    notranscriptSheet.getRange(2, 1, notranscriptRows.length, 8).setValues(notranscriptRows);
  }

  if (resultRows.length > 0) {
    matchSheet.getRange(2, 1, resultRows.length, 13).setValues(resultRows);
  }
  if (reviewRows.length > 0) {
    reviewSheet.getRange(2, 1, reviewRows.length, 15).setValues(reviewRows);
  }
  if (unmatchedRows.length > 0) {
    unmatchedSheet.getRange(2, 1, unmatchedRows.length, 13).setValues(unmatchedRows);
  }

  SpreadsheetApp.getUi().alert(
    '✅ マッチング完了\n' +
    'HIGH（自動確定）: ' + resultRows.length + ' 件\n' +
    'MEDIUM（要確認）: ' + reviewRows.length + ' 件\n' +
    'LOW（文字起こし候補）: ' + unmatchedRows.length + ' 件\n' +
    '未文字起こし動画: ' + notranscriptRows.length + ' 件'
  );
}

/** videoTitles の中から title に最も近いものを返す（combinedScore使用） */
function findBestMatch(title, videoTitles) {
  var bestTitle = '';
  var bestScore = 0;
  var bestIndex = -1;
  var bestBreakdown = null;
  for (var i = 0; i < videoTitles.length; i++) {
    var r = combinedScore(title, videoTitles[i]);
    if (r.total > bestScore) {
      bestScore = r.total;
      bestTitle = videoTitles[i];
      bestIndex = i;
      bestBreakdown = r.breakdown;
    }
  }
  return { title: bestTitle, score: bestScore, index: bestIndex, breakdown: bestBreakdown };
}

// ============================================================
// 合算スコア（4アルゴリズム重み付け）
// ============================================================

function combinedScore(a, b) {
  var sBi  = similarity(a, b);
  var sTri = similarityTrigram(a, b);
  var sTok = similarityToken(a, b);
  var sLcs = similarityLcs(a, b);
  return {
    total: sBi * W_BIGRAM + sTri * W_TRIGRAM + sTok * W_TOKEN + sLcs * W_LCS,
    breakdown: { bigram: sBi, trigram: sTri, token: sTok, lcs: sLcs }
  };
}

// ============================================================
// 文字列加工ユーティリティ
// ============================================================

/**
 * 括弧の削除ルール（【】と（）に適用）:
 *   - 1つだけ & 前に文字がある（先頭が括弧でない）→ 削除
 *   - 1つだけ & 先頭が括弧（前に文字なし）→ 残す
 *   - 2つ以上 → 後ろ（最後）の1つだけ削除、前は残す
 */
function removeBracketsRule(str, allPattern) {
  var matches = str.match(allPattern) || [];
  if (matches.length === 0) {
    return str;
  } else if (matches.length === 1) {
    // 先頭が括弧なら残す、前に文字があれば削除
    return str.search(allPattern) > 0 ? str.replace(allPattern, '') : str;
  } else {
    // 2つ以上: 最後の1つだけ削除
    return removeLastOccurrence(str, allPattern);
  }
}

/** 正規表現にマッチする最後の箇所を削除して返す */
function removeLastOccurrence(str, pattern) {
  var re = new RegExp(pattern.source, 'g');
  var lastMatch = null;
  var lastIndex = -1;
  var m;
  while ((m = re.exec(str)) !== null) {
    lastMatch = m[0];
    lastIndex = m.index;
  }
  if (lastIndex >= 0) {
    return str.slice(0, lastIndex) + str.slice(lastIndex + lastMatch.length);
  }
  return str;
}

/**
 * 表示用の正規化（ユーザーの括弧ルールを適用）
 *   - ツリー文字（└├│）を先頭から除去
 *   - 先頭番号を除去してから括弧ルールを適用
 */
function normalize(str) {
  str = str.replace(/^[└┘├│┤┬┴┼]+/, '');              // 先頭ツリー文字を除去
  str = str.replace(/^[\d１２３４５６７８９０]+[.\s。、．]*/, ''); // 先頭番号を除去
  str = removeBracketsRule(str, /【[^】]*】/g);
  str = removeBracketsRule(str, /[（(][^）)]*[）)]/g);
  return str
    .toLowerCase()
    .replace(/[\s　・「」『』〜～]/g, '');
}

/**
 * マッチング専用の正規化（normalize に加えてプレフィックス除去・全角統一）
 */
function normalizeForMatch(str) {
  str = normalize(str);
  str = str.replace(/[【】]/g, '');

  // 「第X回」「第X話」「vol.X」「no.X」「#X」などを除去
  str = str.replace(/第[\d０-９一二三四五六七八九十百千]+[回話章節]/g, '');
  str = str.replace(/vol[\.\s]*[\d０-９]+/gi, '');
  str = str.replace(/no[\.\s]*[\d０-９]+/gi, '');
  str = str.replace(/#\d+/g, '');
  str = str.replace(/ep(isode)?[\.\s]*\d+/gi, '');

  // 全角英数字→半角
  str = str.replace(/[０-９Ａ-Ｚａ-ｚ]/g, function(c) {
    return String.fromCharCode(c.charCodeAt(0) - 0xFEE0);
  });

  return str;
}

// ============================================================
// 類似度計算 — ビグラム Jaccard（既存）
// ============================================================

function similarity(a, b) {
  if (a === b) return 1.0;
  if (a.length < 2 || b.length < 2) return a === b ? 1.0 : 0.0;

  var aGrams = toBigrams(a);
  var bGrams = toBigrams(b);

  var freq = {};
  aGrams.forEach(function(g) { freq[g] = (freq[g] || 0) + 1; });

  var intersection = 0;
  bGrams.forEach(function(g) {
    if (freq[g] && freq[g] > 0) {
      intersection++;
      freq[g]--;
    }
  });

  var union = aGrams.length + bGrams.length - intersection;
  return union === 0 ? 0 : intersection / union;
}

function toBigrams(str) {
  var grams = [];
  for (var i = 0; i < str.length - 1; i++) {
    grams.push(str.substring(i, i + 2));
  }
  return grams;
}

// ============================================================
// 類似度計算 — トライグラム Jaccard（言い換えに強い）
// ============================================================

function similarityTrigram(a, b) {
  if (a === b) return 1.0;
  if (a.length < 3 || b.length < 3) return a === b ? 1.0 : 0.0;

  var A = toTrigrams(a);
  var B = toTrigrams(b);
  var freq = {};
  A.forEach(function(g) { freq[g] = (freq[g] || 0) + 1; });
  var inter = 0;
  B.forEach(function(g) { if (freq[g] > 0) { inter++; freq[g]--; } });
  var union = A.length + B.length - inter;
  return union === 0 ? 0 : inter / union;
}

function toTrigrams(str) {
  var g = [];
  for (var i = 0; i < str.length - 2; i++) {
    g.push(str.substring(i, i + 3));
  }
  return g;
}

// ============================================================
// 類似度計算 — 内容語トークン Jaccard（省略型に強い）
// ============================================================

function tokenize(str) {
  // 漢字連続・カタカナ連続・英数字連続をトークンとして抽出
  var tokens = str.match(/[一-鿿々]+|[゠-ヿ゛゜ー]+|[a-z0-9]+/gi) || [];
  // 2文字以上のひらがな塊でストップワード以外も追加
  var hira = str.match(/[぀-ゟ]+/g) || [];
  hira.forEach(function(h) {
    if (h.length >= 2 && STOPWORDS.indexOf(h) < 0) tokens.push(h);
  });
  // ストップワード除去
  return tokens.filter(function(t) { return STOPWORDS.indexOf(t) < 0 && t.length >= 1; });
}

function similarityToken(a, b) {
  var A = tokenize(a);
  var B = tokenize(b);
  if (A.length === 0 && B.length === 0) return 1.0;
  if (A.length === 0 || B.length === 0) return 0;

  var setA = {};
  A.forEach(function(t) { setA[t] = true; });
  var inter = 0;
  var seen = {};
  B.forEach(function(t) {
    if (setA[t] && !seen[t]) { inter++; seen[t] = true; }
  });
  var uniq = {};
  A.concat(B).forEach(function(t) { uniq[t] = true; });
  var union = Object.keys(uniq).length;
  return union === 0 ? 0 : inter / union;
}

// ============================================================
// 類似度計算 — 最長共通部分文字列比率（省略型の決定打）
// ============================================================

function similarityLcs(a, b) {
  if (!a || !b) return 0;
  if (a === b) return 1.0;
  var n = a.length, m = b.length;
  // GAS 6分制限対策: 文字数積が大きい場合はビグラムにフォールバック
  if (n * m > 200000) {
    return similarity(a, b);
  }
  var prev = new Array(m + 1).fill(0);
  var curr = new Array(m + 1).fill(0);
  var maxLen = 0;
  for (var i = 1; i <= n; i++) {
    for (var j = 1; j <= m; j++) {
      if (a.charAt(i - 1) === b.charAt(j - 1)) {
        curr[j] = prev[j - 1] + 1;
        if (curr[j] > maxLen) maxLen = curr[j];
      } else {
        curr[j] = 0;
      }
    }
    // 配列スワップ（メモリ再利用）
    var tmp = prev; prev = curr; curr = tmp;
    for (var k = 0; k <= m; k++) curr[k] = 0;
  }
  return maxLen / Math.min(n, m);
}
