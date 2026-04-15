/**
 * X自動運用ツール（Google Sheets + GAS）
 *
 * 全機能を1ファイルにまとめた版。
 * Apps Scriptエディタにこのファイルと Sidebar.html、appsscript.json を貼り付けてください。
 *
 * セットアップ手順は同梱の README.md を参照。
 */

// ============================================================================
// 1. 定数定義
// ============================================================================

const SHEET = {
  SETTINGS: '_settings',
  LOGS: '_logs',
  COSTS: '_costs',
  POSTS_SUFFIX: '_投稿',
  KNOWLEDGE_SUFFIX: '_ナレッジ',
};

const PROP_KEY = {
  X_CLIENT_ID: 'X_CLIENT_ID',
  X_CLIENT_SECRET: 'X_CLIENT_SECRET',
  LLM_PROVIDER: 'LLM_PROVIDER',
  LLM_API_KEY: 'LLM_API_KEY',
  PKCE_VERIFIER_PREFIX: 'PKCE_VERIFIER_',
  ACCOUNT_TOKEN_PREFIX: 'ACCT_TOKEN_',
};

// 投稿シートのカラム定義（1始まり）
const POST_COL = {
  ID: 1,
  TYPE: 2,             // 通常 / 引用
  CREATED_AT: 3,
  SCHEDULED_AT: 4,
  BODY: 5,
  QUOTE_URL: 6,
  APPROVED: 7,         // チェックボックス
  STATUS: 8,           // 下書き/承認済/投稿済/失敗/スキップ
  TWEET_URL: 9,
  IMPRESSIONS: 10,
  LIKES: 11,
  RETWEETS: 12,
  REPLIES: 13,
  LABEL: 14,           // バズ/普通/低反応
  ERROR: 15,
};

const POST_HEADERS = [
  'ID', '種別', '生成日時', '投稿予定時刻', '本文', '引用元URL',
  '承認', '状態', '投稿後URL',
  'インプレ', 'いいね', 'RT', '返信', '評価', 'エラー'
];

const POST_STATUS = {
  DRAFT: '下書き',
  APPROVED: '承認済',
  POSTED: '投稿済',
  FAILED: '失敗',
  SKIPPED: 'スキップ',
};

const LABEL = {
  VIRAL: 'バズ',
  NORMAL: '普通',
  LOW: '低反応',
};

const API_KIND = {
  X_POST: 'x_post',
  X_METRICS: 'x_metrics',
  X_USER_TIMELINE: 'x_user_timeline',
  X_USER_LOOKUP: 'x_user_lookup',
  LLM_GENERATE: 'llm_generate',
  LLM_ANALYZE: 'llm_analyze',
};

const COST_COL = {
  TIMESTAMP: 1,
  ACCOUNT: 2,
  KIND: 3,
  COUNT: 4,
  INPUT_TOKENS: 5,
  OUTPUT_TOKENS: 6,
  USD: 7,
  NOTE: 8,
};

const COST_HEADERS = [
  '日時', 'アカウント', 'API種別', '回数', '入力トークン', '出力トークン', '想定USD', 'メモ'
];

const LLM_MODEL = {
  CLAUDE: 'claude-sonnet-4-6',
  OPENAI: 'gpt-4o-mini',
};


// ============================================================================
// 2. メニュー登録
// ============================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('X運用ツール')
    .addItem('初期化（最初に1回）', 'initializeWorkbook')
    .addSeparator()
    .addItem('アカウント追加', 'showAddAccountSidebar')
    .addItem('OAuth更新（選択行）', 'reauthorizeSelectedAccount')
    .addSeparator()
    .addItem('下書きを生成（選択シート）', 'generateDraftsForActiveSheet')
    .addItem('承認済を投稿（全アカウント）', 'postApprovedAll')
    .addSeparator()
    .addItem('メトリクス更新', 'updateMetricsAll')
    .addItem('学習サマリ更新', 'updateLearningSummaryAll')
    .addItem('ベンチマーク監視を実行', 'runBenchmarkAll')
    .addSeparator()
    .addItem('日次トリガーを設定', 'installDailyTriggers')
    .addItem('日次トリガーを解除', 'removeAllTriggers')
    .addSeparator()
    .addItem('コストレポートを更新', 'refreshCostReport')
    .addToUi();
}

function initializeWorkbook() {
  initializeSettingsSheet_();
  initializeLogsSheet_();
  initializeCostsSheet_();
  refreshCostReport();
  SpreadsheetApp.getUi().alert('初期化が完了しました。\nメニュー「X運用ツール」→「アカウント追加」から始めてください。');
}

function initializeLogsSheet_() {
  const sh = getOrCreateSheet_(SHEET.LOGS);
  if (sh.getLastRow() === 0) {
    setHeaderRow_(sh, ['日時', 'レベル', 'ユーザー', 'メッセージ', 'コンテキスト']);
  }
}


// ============================================================================
// 3. シート操作ヘルパー
// ============================================================================

function getSS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateSheet_(name) {
  const ss = getSS_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function setHeaderRow_(sheet, headers) {
  const range = sheet.getRange(1, 1, 1, headers.length);
  range.setValues([headers]);
  range.setFontWeight('bold').setBackground('#f1f3f4');
  sheet.setFrozenRows(1);
}

function findRowById_(sheet, idColumn, id) {
  const last = sheet.getLastRow();
  if (last < 2) return -1;
  const values = sheet.getRange(2, idColumn, last - 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function listAccountNames_() {
  const sh = getOrCreateSheet_(SHEET.SETTINGS);
  const data = sh.getDataRange().getValues();
  const names = [];
  let inAccountSection = false;
  for (let i = 0; i < data.length; i++) {
    const cell = String(data[i][0] || '');
    if (cell === 'アカウント一覧') { inAccountSection = true; continue; }
    if (inAccountSection) {
      if (cell === '' || cell === 'APIコスト' || cell === '共通設定') break;
      if (cell === 'アカウント名') continue;
      names.push({
        name: cell,
        displayName: data[i][1] || '',
        oauthStatus: data[i][2] || '',
        autoMode: data[i][3] || '承認制',
        status: data[i][4] || '',
        rowIndex: i + 1,
      });
    }
  }
  return names;
}

function getAccountByName_(name) {
  return listAccountNames_().find(a => a.name === name);
}

function postsSheetName_(account) { return account + SHEET.POSTS_SUFFIX; }
function knowledgeSheetName_(account) { return account + SHEET.KNOWLEDGE_SUFFIX; }

function newId_() {
  return Utilities.getUuid().substring(0, 8);
}

function fmtDate_(d) {
  return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
}


// ============================================================================
// 4. ログ
// ============================================================================

function log_(level, message, context) {
  const sh = getOrCreateSheet_(SHEET.LOGS);
  if (sh.getLastRow() === 0) {
    setHeaderRow_(sh, ['日時', 'レベル', 'ユーザー', 'メッセージ', 'コンテキスト']);
  }
  const user = (Session.getActiveUser() && Session.getActiveUser().getEmail()) || 'unknown';
  sh.appendRow([fmtDate_(new Date()), level, user, String(message), context ? JSON.stringify(context) : '']);
  console.log(`[${level}] ${message}`, context || '');
}

function logInfo_(msg, ctx)  { log_('INFO',  msg, ctx); }
function logWarn_(msg, ctx)  { log_('WARN',  msg, ctx); }
function logError_(msg, ctx) { log_('ERROR', msg, ctx); }


// ============================================================================
// 5. 設定シート初期化・アカウント追加
// ============================================================================

function initializeSettingsSheet_() {
  const sh = getOrCreateSheet_(SHEET.SETTINGS);
  if (sh.getLastRow() > 0) return;

  sh.setColumnWidths(1, 6, 160);

  let row = 1;
  sh.getRange(row, 1).setValue('X運用ダッシュボード設定').setFontSize(14).setFontWeight('bold');
  row += 2;

  sh.getRange(row, 1).setValue('LLM設定').setFontWeight('bold').setBackground('#fff2cc');
  row++;
  sh.getRange(row, 1, 1, 2).setValues([['LLMプロバイダ', 'スクリプトプロパティ参照']]);
  sh.getRange(row, 2).setNote('Apps Script のスクリプトプロパティ LLM_PROVIDER に "claude" または "openai" を設定してください');
  row++;
  sh.getRange(row, 1, 1, 2).setValues([['LLM APIキー', '（スクリプトプロパティに保存）']]);
  sh.getRange(row, 2).setNote('スクリプトプロパティ LLM_API_KEY に登録');
  row += 2;

  sh.getRange(row, 1).setValue('共通設定').setFontWeight('bold').setBackground('#fff2cc');
  row++;
  const commonSettings = [
    ['1日の自動下書き生成数', 3],
    ['投稿予定時刻（カンマ区切り、HH:mm）', '09:00,12:30,19:00'],
    ['バズ判定: いいね閾値', 100],
    ['低反応判定: いいね閾値', 5],
    ['USD/JPY換算レート', 155],
  ];
  sh.getRange(row, 1, commonSettings.length, 2).setValues(commonSettings);
  row += commonSettings.length + 1;

  sh.getRange(row, 1).setValue('アカウント一覧').setFontWeight('bold').setBackground('#d9ead3');
  row++;
  const accountHeaders = ['アカウント名', '表示名', 'OAuth状態', '自動投稿モード', 'ステータス'];
  sh.getRange(row, 1, 1, 5).setValues([accountHeaders]).setFontWeight('bold');
  row++;
  for (let i = 0; i < 10; i++) {
    sh.getRange(row + i, 4).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['承認制', '自動'], true).build()
    );
  }
  row += 11;

  sh.getRange(row, 1).setValue('APIコスト').setFontWeight('bold').setBackground('#cfe2f3');
  row++;
  sh.getRange(row, 1).setValue('単価設定（編集可・USD）').setFontStyle('italic');
  row++;
  const priceHeaders = ['項目', '単価USD', '単位', '備考'];
  sh.getRange(row, 1, 1, 4).setValues([priceHeaders]).setFontWeight('bold');
  row++;
  const prices = [
    ['X 投稿API（POST）',           0.001,  '/1回', 'X API v2 tweets POST の想定単価。最新料金で要更新'],
    ['X メトリクス取得',            0.0005, '/1回', 'tweet lookup の想定単価'],
    ['X ユーザータイムライン取得', 0.0010,  '/1回', 'users/:id/tweets の想定単価'],
    ['X ユーザールックアップ',     0.0001,  '/1回', 'users/by/username の想定単価'],
    ['LLM 入力（Claude Sonnet）',  0.003,   '/1Kトークン', '生成・分析の入力'],
    ['LLM 出力（Claude Sonnet）',  0.015,   '/1Kトークン', '生成・分析の出力'],
  ];
  sh.getRange(row, 1, prices.length, 4).setValues(prices);
  row += prices.length + 1;

  sh.getRange(row, 1).setValue('当月の使用状況（自動更新）').setFontStyle('italic');
  row++;
  const usageHeaders = ['API種別', '回数', '入力トークン', '出力トークン', '想定USD', '想定JPY'];
  sh.getRange(row, 1, 1, 6).setValues([usageHeaders]).setFontWeight('bold');
  row++;
  const usageRows = [
    ['X 投稿API',                  0, 0, 0, 0, 0],
    ['X メトリクス取得',           0, 0, 0, 0, 0],
    ['X ユーザータイムライン',     0, 0, 0, 0, 0],
    ['X ユーザールックアップ',     0, 0, 0, 0, 0],
    ['LLM 生成',                   0, 0, 0, 0, 0],
    ['LLM 分析',                   0, 0, 0, 0, 0],
    ['合計',                       0, 0, 0, 0, 0],
  ];
  sh.getRange(row, 1, usageRows.length, 6).setValues(usageRows);
  sh.getRange(row + usageRows.length - 1, 1, 1, 6).setFontWeight('bold').setBackground('#fce5cd');
  row += usageRows.length + 1;

  sh.getRange(row, 1).setValue('月末予測（現ペース継続時）').setFontStyle('italic');
  row++;
  sh.getRange(row, 1, 2, 2).setValues([
    ['想定USD', 0],
    ['想定JPY', 0],
  ]);
}

function showAddAccountSidebar() {
  const html = HtmlService.createTemplateFromFile('Sidebar')
    .evaluate()
    .setTitle('Xアカウント追加');
  SpreadsheetApp.getUi().showSidebar(html);
}

function registerAccount_(accountName, displayName, userId) {
  const sh = getOrCreateSheet_(SHEET.SETTINGS);
  const data = sh.getDataRange().getValues();

  let sectionStart = -1;
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === 'アカウント一覧') { sectionStart = i + 2; break; }
  }
  if (sectionStart < 0) throw new Error('設定シートの初期化が必要です');

  let targetRow = -1;
  for (let i = sectionStart; i < data.length; i++) {
    const v = String(data[i][0] || '');
    if (v === '' && targetRow < 0) targetRow = i + 1;
    if (v === accountName) { targetRow = i + 1; break; }
    if (v === 'APIコスト') break;
  }
  if (targetRow < 0) throw new Error('アカウント枠が満杯です。設定シートの空行を増やしてください');

  sh.getRange(targetRow, 1, 1, 5).setValues([[
    accountName, displayName || accountName, '認証済', '承認制', '稼働中'
  ]]);

  initializePostsSheet_(accountName);
  initializeKnowledgeSheet_(accountName, displayName);
  logInfo_('アカウント登録', { accountName, userId });
}

function initializePostsSheet_(accountName) {
  const name = postsSheetName_(accountName);
  const sh = getOrCreateSheet_(name);
  if (sh.getLastRow() === 0) {
    setHeaderRow_(sh, POST_HEADERS);
    sh.setColumnWidth(POST_COL.BODY, 400);
    sh.setColumnWidth(POST_COL.ERROR, 200);
    sh.getRange(2, POST_COL.APPROVED, 200, 1).insertCheckboxes();
  }
}

function initializeKnowledgeSheet_(accountName, displayName) {
  const name = knowledgeSheetName_(accountName);
  const sh = getOrCreateSheet_(name);
  if (sh.getLastRow() > 0) return;

  let row = 1;
  sh.getRange(row, 1).setValue(`${displayName || accountName} のナレッジ`).setFontSize(14).setFontWeight('bold');
  row += 2;

  sh.getRange(row, 1).setValue('ペルソナ').setFontWeight('bold').setBackground('#fff2cc');
  row++;
  const personaItems = [
    ['性格・口調', '例: 親しみやすく、語尾は「〜だよ」'],
    ['得意トピック', '例: 生成AI / SaaS / スタートアップ'],
    ['NGワード', '例: 政治, 宗教'],
    ['投稿スタイル', '例: 1ツイート完結型・絵文字少なめ'],
  ];
  sh.getRange(row, 1, personaItems.length, 2).setValues(personaItems);
  sh.setColumnWidth(2, 400);
  row += personaItems.length + 1;

  sh.getRange(row, 1).setValue('ナレッジ・ネタ帳').setFontWeight('bold').setBackground('#fff2cc');
  row++;
  sh.getRange(row, 1, 5, 2).setValues([
    ['ネタ1', ''], ['ネタ2', ''], ['ネタ3', ''], ['参照URL', ''], ['PR訴求点', ''],
  ]);
  row += 6;

  sh.getRange(row, 1).setValue('ベンチマークアカウント').setFontWeight('bold').setBackground('#d9ead3');
  row++;
  sh.getRange(row, 1, 1, 3).setValues([['@handle', '引用判定: いいね閾値', 'メモ']]).setFontWeight('bold');
  row++;
  for (let i = 0; i < 5; i++) {
    sh.getRange(row + i, 2).setValue(500);
  }
  row += 6;

  sh.getRange(row, 1).setValue('学習結果（AI自動更新）').setFontWeight('bold').setBackground('#cfe2f3');
  row++;
  sh.getRange(row, 1, 3, 2).setValues([
    ['バズ投稿の傾向', '（次回更新時に自動入力）'],
    ['低反応投稿の傾向', '（次回更新時に自動入力）'],
    ['次に試すべき方向性', '（次回更新時に自動入力）'],
  ]);
  sh.getRange(row, 2, 3, 1).setWrap(true);
}

function reauthorizeSelectedAccount() {
  showAddAccountSidebar();
}

// Sidebar.html から呼ばれる公開関数（google.script.run は _ 末尾を呼べない）
function startXOAuth(accountName) {
  return startXOAuth_(accountName);
}
function getCallbackUrl() {
  return getCallbackUrl_();
}


// ============================================================================
// 6. X API（OAuth 2.0 PKCE / 投稿 / 取得 / 引用）
// ============================================================================

const X_API_BASE = 'https://api.x.com/2';
const X_OAUTH_AUTHORIZE = 'https://twitter.com/i/oauth2/authorize';
const X_OAUTH_TOKEN = 'https://api.x.com/2/oauth2/token';

function startXOAuth_(accountName) {
  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty(PROP_KEY.X_CLIENT_ID);
  if (!clientId) throw new Error('X_CLIENT_ID がスクリプトプロパティに未設定です');

  const verifier = generatePkceVerifier_();
  const challenge = generatePkceChallenge_(verifier);
  PropertiesService.getUserProperties().setProperty(PROP_KEY.PKCE_VERIFIER_PREFIX + accountName, verifier);

  const state = Utilities.base64EncodeWebSafe(JSON.stringify({ a: accountName, n: Date.now() }));
  const redirectUri = getCallbackUrl_();
  const scopes = ['tweet.read', 'tweet.write', 'users.read', 'offline.access'].join(' ');

  return `${X_OAUTH_AUTHORIZE}?response_type=code` +
    `&client_id=${encodeURIComponent(clientId)}` +
    `&redirect_uri=${encodeURIComponent(redirectUri)}` +
    `&scope=${encodeURIComponent(scopes)}` +
    `&state=${encodeURIComponent(state)}` +
    `&code_challenge=${encodeURIComponent(challenge)}` +
    `&code_challenge_method=S256`;
}

function getCallbackUrl_() {
  const scriptId = ScriptApp.getScriptId();
  return `https://script.google.com/macros/d/${scriptId}/usercallback`;
}

function doGet(e) {
  if (!e || !e.parameter || !e.parameter.code) {
    return HtmlService.createHtmlOutput('Invalid callback');
  }
  const stateRaw = e.parameter.state;
  const state = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(stateRaw)).getDataAsString());
  const accountName = state.a;
  const verifier = PropertiesService.getUserProperties().getProperty(PROP_KEY.PKCE_VERIFIER_PREFIX + accountName);
  if (!verifier) {
    return HtmlService.createHtmlOutput('PKCE verifier not found. Please retry.');
  }

  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty(PROP_KEY.X_CLIENT_ID);
  const clientSecret = props.getProperty(PROP_KEY.X_CLIENT_SECRET);

  const tokenRes = UrlFetchApp.fetch(X_OAUTH_TOKEN, {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: {
      grant_type: 'authorization_code',
      code: e.parameter.code,
      redirect_uri: getCallbackUrl_(),
      client_id: clientId,
      code_verifier: verifier,
    },
    headers: clientSecret ? { Authorization: 'Basic ' + Utilities.base64Encode(clientId + ':' + clientSecret) } : {},
    muteHttpExceptions: true,
  });
  const code = tokenRes.getResponseCode();
  if (code !== 200) {
    logError_('OAuthトークン交換失敗', { code, body: tokenRes.getContentText() });
    return HtmlService.createHtmlOutput('Token exchange failed: ' + tokenRes.getContentText());
  }
  const token = JSON.parse(tokenRes.getContentText());
  saveAccountToken_(accountName, token);

  const me = xGetMe_(accountName);
  registerAccount_(accountName, me.name || accountName, me.id);

  return HtmlService.createHtmlOutput('<p>連携が完了しました。このタブを閉じてください。</p>');
}

function generatePkceVerifier_() {
  const bytes = [];
  for (let i = 0; i < 32; i++) bytes.push(Math.floor(Math.random() * 256));
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
}

function generatePkceChallenge_(verifier) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, verifier, Utilities.Charset.US_ASCII);
  return Utilities.base64EncodeWebSafe(digest).replace(/=+$/, '');
}

function saveAccountToken_(accountName, token) {
  const data = Object.assign({}, token, { obtained_at: Date.now() });
  PropertiesService.getScriptProperties().setProperty(PROP_KEY.ACCOUNT_TOKEN_PREFIX + accountName, JSON.stringify(data));
}

function loadAccountToken_(accountName) {
  const raw = PropertiesService.getScriptProperties().getProperty(PROP_KEY.ACCOUNT_TOKEN_PREFIX + accountName);
  if (!raw) throw new Error(`アカウント ${accountName} のトークンが見つかりません。再認証してください`);
  return JSON.parse(raw);
}

function refreshAccountTokenIfNeeded_(accountName) {
  const t = loadAccountToken_(accountName);
  const ageSec = (Date.now() - t.obtained_at) / 1000;
  if (ageSec < (t.expires_in || 7200) - 300) return t.access_token;

  if (!t.refresh_token) throw new Error('refresh_token なし。再認証が必要');
  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty(PROP_KEY.X_CLIENT_ID);
  const clientSecret = props.getProperty(PROP_KEY.X_CLIENT_SECRET);
  const res = UrlFetchApp.fetch(X_OAUTH_TOKEN, {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: {
      grant_type: 'refresh_token',
      refresh_token: t.refresh_token,
      client_id: clientId,
    },
    headers: clientSecret ? { Authorization: 'Basic ' + Utilities.base64Encode(clientId + ':' + clientSecret) } : {},
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    logError_('トークン更新失敗', { body: res.getContentText() });
    throw new Error('トークン更新失敗');
  }
  const fresh = JSON.parse(res.getContentText());
  saveAccountToken_(accountName, Object.assign({ refresh_token: t.refresh_token }, fresh));
  return fresh.access_token;
}

function xRequest_(accountName, method, path, body, queryParams) {
  const accessToken = refreshAccountTokenIfNeeded_(accountName);
  let url = X_API_BASE + path;
  if (queryParams) {
    const qp = Object.keys(queryParams).map(k => `${k}=${encodeURIComponent(queryParams[k])}`).join('&');
    url += (url.includes('?') ? '&' : '?') + qp;
  }
  const opts = {
    method: method,
    headers: { Authorization: 'Bearer ' + accessToken },
    muteHttpExceptions: true,
  };
  if (body) {
    opts.contentType = 'application/json';
    opts.payload = JSON.stringify(body);
  }
  const res = UrlFetchApp.fetch(url, opts);
  const code = res.getResponseCode();
  const text = res.getContentText();
  if (code >= 300) {
    logError_('X API error', { method, path, code, text });
    throw new Error(`X API ${code}: ${text}`);
  }
  return JSON.parse(text);
}

function xGetMe_(accountName) {
  const r = xRequest_(accountName, 'get', '/users/me');
  recordCost_(accountName, API_KIND.X_USER_LOOKUP, 1, 0, 0, '/users/me');
  return r.data || {};
}

function xPostTweet_(accountName, text, quoteTweetId) {
  const body = { text: text };
  if (quoteTweetId) body.quote_tweet_id = quoteTweetId;
  const r = xRequest_(accountName, 'post', '/tweets', body);
  recordCost_(accountName, API_KIND.X_POST, 1, 0, 0, quoteTweetId ? 'quote' : 'normal');
  return r.data;
}

function xGetTweetMetrics_(accountName, tweetIds) {
  const ids = tweetIds.join(',');
  const r = xRequest_(accountName, 'get', '/tweets', null, {
    ids: ids,
    'tweet.fields': 'public_metrics,created_at',
  });
  recordCost_(accountName, API_KIND.X_METRICS, tweetIds.length, 0, 0, 'lookup');
  return r.data || [];
}

function xLookupUserByHandle_(accountName, handle) {
  const clean = handle.replace(/^@/, '');
  const r = xRequest_(accountName, 'get', `/users/by/username/${encodeURIComponent(clean)}`);
  recordCost_(accountName, API_KIND.X_USER_LOOKUP, 1, 0, 0, handle);
  return r.data;
}

function xGetUserTimeline_(accountName, userId, maxResults) {
  const r = xRequest_(accountName, 'get', `/users/${userId}/tweets`, null, {
    max_results: Math.min(Math.max(maxResults || 10, 5), 100),
    'tweet.fields': 'public_metrics,created_at,referenced_tweets',
    exclude: 'replies,retweets',
  });
  recordCost_(accountName, API_KIND.X_USER_TIMELINE, 1, 0, 0, `user=${userId}`);
  return r.data || [];
}

function extractTweetIdFromUrl_(url) {
  const m = String(url || '').match(/status\/(\d+)/);
  return m ? m[1] : null;
}


// ============================================================================
// 7. LLM API（Claude / OpenAI）
// ============================================================================

function callLlm_(systemPrompt, userPrompt, opts) {
  const provider = (PropertiesService.getScriptProperties().getProperty(PROP_KEY.LLM_PROVIDER) || 'claude').toLowerCase();
  const apiKey = PropertiesService.getScriptProperties().getProperty(PROP_KEY.LLM_API_KEY);
  if (!apiKey) throw new Error('LLM_API_KEY が未設定です');

  opts = opts || {};
  const account = opts.account || '';
  const kind = opts.kind || API_KIND.LLM_GENERATE;

  if (provider === 'openai') {
    return callOpenAI_(apiKey, systemPrompt, userPrompt, account, kind, opts);
  }
  return callClaude_(apiKey, systemPrompt, userPrompt, account, kind, opts);
}

function callClaude_(apiKey, system, user, account, kind, opts) {
  const body = {
    model: opts.model || LLM_MODEL.CLAUDE,
    max_tokens: opts.maxTokens || 1024,
    system: system,
    messages: [{ role: 'user', content: user }],
  };
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01',
    },
    payload: JSON.stringify(body),
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() >= 300) {
    logError_('Claude API error', { code: res.getResponseCode(), body: res.getContentText() });
    throw new Error('Claude API error: ' + res.getContentText());
  }
  const data = JSON.parse(res.getContentText());
  const text = (data.content && data.content[0] && data.content[0].text) || '';
  const inTok = (data.usage && data.usage.input_tokens) || 0;
  const outTok = (data.usage && data.usage.output_tokens) || 0;
  recordCost_(account, kind, 1, inTok, outTok, 'claude');
  return text;
}

function callOpenAI_(apiKey, system, user, account, kind, opts) {
  const body = {
    model: opts.model || LLM_MODEL.OPENAI,
    max_tokens: opts.maxTokens || 1024,
    messages: [
      { role: 'system', content: system },
      { role: 'user', content: user },
    ],
  };
  const res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify(body),
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() >= 300) {
    logError_('OpenAI API error', { code: res.getResponseCode(), body: res.getContentText() });
    throw new Error('OpenAI API error: ' + res.getContentText());
  }
  const data = JSON.parse(res.getContentText());
  const text = (data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content) || '';
  const inTok = (data.usage && data.usage.prompt_tokens) || 0;
  const outTok = (data.usage && data.usage.completion_tokens) || 0;
  recordCost_(account, kind, 1, inTok, outTok, 'openai');
  return text;
}

function parseJsonFromLlm_(text) {
  const m = text.match(/```(?:json)?\s*([\s\S]*?)```/);
  const raw = (m ? m[1] : text).trim();
  return JSON.parse(raw);
}


// ============================================================================
// 8. 投稿生成・実行
// ============================================================================

function generateDraftsForActiveSheet() {
  const sh = SpreadsheetApp.getActiveSheet();
  const name = sh.getName();
  if (!name.endsWith(SHEET.POSTS_SUFFIX) && !name.endsWith(SHEET.KNOWLEDGE_SUFFIX)) {
    SpreadsheetApp.getUi().alert('アカウント別シートを開いた状態で実行してください');
    return;
  }
  const account = name.replace(SHEET.POSTS_SUFFIX, '').replace(SHEET.KNOWLEDGE_SUFFIX, '');
  const n = getCommonSetting_('1日の自動下書き生成数') || 3;
  const drafts = generateDrafts_(account, n);
  appendDraftsToSheet_(account, drafts);
  SpreadsheetApp.getUi().alert(`${drafts.length}件の下書きを生成しました`);
}

function generateDrafts_(accountName, count) {
  const knowledge = readKnowledge_(accountName);
  const learning = knowledge.learning || {};

  const system = `あなたはX(旧Twitter)の投稿文を作るプロフェッショナルです。指定されたペルソナとナレッジに沿って、エンゲージメントの高い日本語の投稿を作成してください。\n出力は厳密にJSON配列形式で、各要素は {"text": "投稿文"} の形にしてください。\n制約: 各投稿は140文字以内。NGワードは絶対に使わない。ハッシュタグは1〜2個まで。`;

  const learningBlock = (learning.viral || learning.low || learning.next)
    ? `\n\n【過去の学習結果】\n- バズ傾向: ${learning.viral || '不明'}\n- 低反応傾向: ${learning.low || '不明'}\n- 次に試す方向性: ${learning.next || '不明'}` : '';

  const user = `# ペルソナ\n性格・口調: ${knowledge.persona.tone || ''}\n得意トピック: ${knowledge.persona.topics || ''}\nNGワード: ${knowledge.persona.ng || 'なし'}\n投稿スタイル: ${knowledge.persona.style || ''}\n\n# ナレッジ・ネタ帳\n${(knowledge.knowledge || []).map(k => `- ${k.label}: ${k.value}`).join('\n')}${learningBlock}\n\n# 指示\n上記をふまえ、${count}件の投稿案を作ってください。互いに重複せず、それぞれ違う角度・切り口にしてください。`;

  const text = callLlm_(system, user, { account: accountName, kind: API_KIND.LLM_GENERATE, maxTokens: 1200 });
  let arr;
  try { arr = parseJsonFromLlm_(text); } catch (err) {
    logError_('LLM出力JSONパース失敗', { text });
    throw new Error('LLM出力のパースに失敗しました');
  }
  if (!Array.isArray(arr)) throw new Error('LLM出力が配列ではありません');
  return arr.map(o => String(o.text || '')).filter(t => t.trim().length > 0);
}

function appendDraftsToSheet_(accountName, drafts) {
  const sh = getOrCreateSheet_(postsSheetName_(accountName));
  if (sh.getLastRow() === 0) {
    setHeaderRow_(sh, POST_HEADERS);
    sh.getRange(2, POST_COL.APPROVED, 200, 1).insertCheckboxes();
  }
  const scheduledTimes = getScheduledTimes_();
  const now = new Date();
  drafts.forEach((text, idx) => {
    const sched = nextScheduledDate_(now, scheduledTimes, idx);
    const row = [
      newId_(), '通常', fmtDate_(now), fmtDate_(sched), text, '',
      false, POST_STATUS.DRAFT, '',
      '', '', '', '', '', ''
    ];
    sh.appendRow(row);
    sh.getRange(sh.getLastRow(), POST_COL.APPROVED).insertCheckboxes();
  });
}

function getScheduledTimes_() {
  const raw = getCommonSetting_('投稿予定時刻（カンマ区切り、HH:mm）') || '09:00,12:30,19:00';
  return String(raw).split(',').map(s => s.trim()).filter(Boolean);
}

function nextScheduledDate_(base, hhmmList, offsetIdx) {
  const result = new Date(base);
  const hhmm = hhmmList[offsetIdx % hhmmList.length];
  const [h, m] = hhmm.split(':').map(Number);
  result.setHours(h, m, 0, 0);
  const dayOffset = Math.floor(offsetIdx / hhmmList.length);
  result.setDate(result.getDate() + dayOffset + (result <= base && dayOffset === 0 ? 1 : 0));
  return result;
}

function getCommonSetting_(label) {
  const sh = getOrCreateSheet_(SHEET.SETTINGS);
  const data = sh.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === label) return data[i][1];
  }
  return null;
}

function postApprovedAll() {
  const accounts = listAccountNames_();
  let posted = 0, failed = 0, skipped = 0;
  accounts.forEach(acc => {
    if (!acc.name) return;
    try {
      const r = postApprovedForAccount_(acc.name, acc.autoMode);
      posted += r.posted; failed += r.failed; skipped += r.skipped;
    } catch (err) {
      logError_('投稿バッチ失敗', { account: acc.name, error: String(err) });
    }
  });
  SpreadsheetApp.getUi().alert(`投稿: ${posted} / 失敗: ${failed} / 待機: ${skipped}`);
}

function postApprovedForAccount_(accountName, autoMode) {
  const sh = getOrCreateSheet_(postsSheetName_(accountName));
  const last = sh.getLastRow();
  if (last < 2) return { posted: 0, failed: 0, skipped: 0 };

  const range = sh.getRange(2, 1, last - 1, POST_HEADERS.length);
  const values = range.getValues();
  const now = new Date();
  let posted = 0, failed = 0, skipped = 0;

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const status = row[POST_COL.STATUS - 1];
    if (status !== POST_STATUS.DRAFT && status !== POST_STATUS.APPROVED) continue;

    const approved = row[POST_COL.APPROVED - 1] === true;
    const isQuote = row[POST_COL.TYPE - 1] === '引用';
    if (autoMode === '自動' && !isQuote) {
      // 自動モード: 承認チェックは不要
    } else if (!approved) {
      skipped++; continue;
    }

    const sched = row[POST_COL.SCHEDULED_AT - 1];
    if (sched && new Date(sched) > now) { skipped++; continue; }

    try {
      const text = String(row[POST_COL.BODY - 1]);
      const quoteUrl = row[POST_COL.QUOTE_URL - 1];
      const quoteId = quoteUrl ? extractTweetIdFromUrl_(quoteUrl) : null;
      const result = xPostTweet_(accountName, text, quoteId);
      const tweetUrl = `https://x.com/i/status/${result.id}`;
      sh.getRange(i + 2, POST_COL.STATUS).setValue(POST_STATUS.POSTED);
      sh.getRange(i + 2, POST_COL.TWEET_URL).setValue(tweetUrl);
      sh.getRange(i + 2, POST_COL.ERROR).setValue('');
      posted++;
      logInfo_('投稿成功', { account: accountName, id: result.id });
    } catch (err) {
      sh.getRange(i + 2, POST_COL.STATUS).setValue(POST_STATUS.FAILED);
      sh.getRange(i + 2, POST_COL.ERROR).setValue(String(err).substring(0, 200));
      failed++;
    }
    Utilities.sleep(500);
  }
  return { posted, failed, skipped };
}

function readKnowledge_(accountName) {
  const sh = getOrCreateSheet_(knowledgeSheetName_(accountName));
  const data = sh.getDataRange().getValues();
  const result = { persona: {}, knowledge: [], benchmarks: [], learning: {} };
  let section = '';
  for (let i = 0; i < data.length; i++) {
    const a = String(data[i][0] || '');
    const b = data[i][1];
    if (a === 'ペルソナ') { section = 'persona'; continue; }
    if (a === 'ナレッジ・ネタ帳') { section = 'knowledge'; continue; }
    if (a === 'ベンチマークアカウント') { section = 'benchmark'; continue; }
    if (a === '学習結果（AI自動更新）') { section = 'learning'; continue; }
    if (!a) continue;

    if (section === 'persona') {
      if (a === '性格・口調') result.persona.tone = b;
      else if (a === '得意トピック') result.persona.topics = b;
      else if (a === 'NGワード') result.persona.ng = b;
      else if (a === '投稿スタイル') result.persona.style = b;
    } else if (section === 'knowledge') {
      if (a !== '@handle') result.knowledge.push({ label: a, value: b });
    } else if (section === 'benchmark') {
      if (a === '@handle') continue;
      if (a.startsWith('@') || /^[A-Za-z0-9_]+$/.test(a)) {
        result.benchmarks.push({ handle: a, threshold: Number(b) || 500, note: data[i][2] || '' });
      }
    } else if (section === 'learning') {
      if (a === 'バズ投稿の傾向') result.learning.viral = b;
      else if (a === '低反応投稿の傾向') result.learning.low = b;
      else if (a === '次に試すべき方向性') result.learning.next = b;
    }
  }
  return result;
}


// ============================================================================
// 9. メトリクス取得・評価ラベリング・学習サマリ
// ============================================================================

function updateMetricsAll() {
  const accounts = listAccountNames_();
  let total = 0;
  accounts.forEach(acc => {
    if (!acc.name) return;
    try { total += updateMetricsForAccount_(acc.name); }
    catch (err) { logError_('メトリクス更新失敗', { account: acc.name, error: String(err) }); }
  });
  SpreadsheetApp.getUi().alert(`メトリクスを更新しました（${total}件）`);
}

function updateMetricsForAccount_(accountName) {
  const sh = getOrCreateSheet_(postsSheetName_(accountName));
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const values = sh.getRange(2, 1, last - 1, POST_HEADERS.length).getValues();

  const targets = [];
  for (let i = 0; i < values.length; i++) {
    const status = values[i][POST_COL.STATUS - 1];
    const url = values[i][POST_COL.TWEET_URL - 1];
    if (status === POST_STATUS.POSTED && url) {
      const id = extractTweetIdFromUrl_(url);
      if (id) targets.push({ id, rowIdx: i + 2 });
    }
  }
  if (targets.length === 0) return 0;

  const idMap = {};
  targets.forEach(t => idMap[t.id] = t.rowIdx);

  const viralThreshold = Number(getCommonSetting_('バズ判定: いいね閾値')) || 100;
  const lowThreshold = Number(getCommonSetting_('低反応判定: いいね閾値')) || 5;

  let updated = 0;
  for (let i = 0; i < targets.length; i += 100) {
    const batch = targets.slice(i, i + 100);
    const tweets = xGetTweetMetrics_(accountName, batch.map(t => t.id));
    tweets.forEach(tw => {
      const rowIdx = idMap[tw.id];
      if (!rowIdx) return;
      const m = tw.public_metrics || {};
      const impr = m.impression_count || 0;
      const likes = m.like_count || 0;
      const rt = m.retweet_count || 0;
      const rep = m.reply_count || 0;
      let label = LABEL.NORMAL;
      if (likes >= viralThreshold) label = LABEL.VIRAL;
      else if (likes <= lowThreshold) label = LABEL.LOW;
      sh.getRange(rowIdx, POST_COL.IMPRESSIONS, 1, 4).setValues([[impr, likes, rt, rep]]);
      sh.getRange(rowIdx, POST_COL.LABEL).setValue(label);
      updated++;
    });
  }
  return updated;
}

function updateLearningSummaryAll() {
  const accounts = listAccountNames_();
  accounts.forEach(acc => {
    if (!acc.name) return;
    try { updateLearningSummary_(acc.name); }
    catch (err) { logError_('学習サマリ失敗', { account: acc.name, error: String(err) }); }
  });
  SpreadsheetApp.getUi().alert('学習サマリを更新しました');
}

function updateLearningSummary_(accountName) {
  const sh = getOrCreateSheet_(postsSheetName_(accountName));
  const last = sh.getLastRow();
  if (last < 2) return;
  const values = sh.getRange(2, 1, last - 1, POST_HEADERS.length).getValues();

  const recent = values
    .filter(r => r[POST_COL.STATUS - 1] === POST_STATUS.POSTED && r[POST_COL.LABEL - 1])
    .slice(-30)
    .map(r => ({
      body: r[POST_COL.BODY - 1],
      likes: r[POST_COL.LIKES - 1],
      impressions: r[POST_COL.IMPRESSIONS - 1],
      label: r[POST_COL.LABEL - 1],
    }));
  if (recent.length < 3) return;

  const system = `あなたはSNS分析の専門家です。過去の投稿データから「バズる傾向」「低反応の原因」「次に試すべき方向性」を簡潔に分析してください。\n出力はJSONで {"viral": "...", "low": "...", "next": "..."} の形式。各項目1〜3文。`;
  const user = `# 直近${recent.length}件の投稿データ\n${JSON.stringify(recent, null, 2)}\n\nバズ・低反応の特徴と、次の方向性を分析してください。`;
  const text = callLlm_(system, user, { account: accountName, kind: API_KIND.LLM_ANALYZE, maxTokens: 800 });
  let parsed;
  try { parsed = parseJsonFromLlm_(text); }
  catch (err) { logError_('学習サマリJSON失敗', { text }); return; }

  const ksh = getOrCreateSheet_(knowledgeSheetName_(accountName));
  const data = ksh.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    const a = String(data[i][0] || '');
    if (a === 'バズ投稿の傾向') ksh.getRange(i + 1, 2).setValue(parsed.viral || '');
    else if (a === '低反応投稿の傾向') ksh.getRange(i + 1, 2).setValue(parsed.low || '');
    else if (a === '次に試すべき方向性') ksh.getRange(i + 1, 2).setValue(parsed.next || '');
  }
  logInfo_('学習サマリ更新', { account: accountName });
}


// ============================================================================
// 10. ベンチマーク監視・引用ポスト下書き生成
// ============================================================================

function runBenchmarkAll() {
  const accounts = listAccountNames_();
  let total = 0;
  accounts.forEach(acc => {
    if (!acc.name) return;
    try { total += runBenchmarkForAccount_(acc.name); }
    catch (err) { logError_('ベンチマーク監視失敗', { account: acc.name, error: String(err) }); }
  });
  SpreadsheetApp.getUi().alert(`引用ポスト下書きを${total}件生成しました（要承認）`);
}

function runBenchmarkForAccount_(accountName) {
  const knowledge = readKnowledge_(accountName);
  if (!knowledge.benchmarks || knowledge.benchmarks.length === 0) return 0;

  const existing = collectExistingQuoteIds_(accountName);

  let generated = 0;
  for (const bm of knowledge.benchmarks) {
    try {
      const user = xLookupUserByHandle_(accountName, bm.handle);
      if (!user || !user.id) continue;
      const tweets = xGetUserTimeline_(accountName, user.id, 10);

      const candidates = tweets.filter(t => {
        const likes = (t.public_metrics && t.public_metrics.like_count) || 0;
        return likes >= bm.threshold && !existing[t.id];
      });

      for (const t of candidates) {
        const draft = generateQuoteDraft_(accountName, knowledge, bm.handle, t);
        appendQuoteDraft_(accountName, draft, `https://x.com/${bm.handle.replace(/^@/, '')}/status/${t.id}`);
        existing[t.id] = true;
        generated++;
      }
    } catch (err) {
      logError_('ベンチマーク個別失敗', { account: accountName, handle: bm.handle, error: String(err) });
    }
  }
  return generated;
}

function collectExistingQuoteIds_(accountName) {
  const sh = getOrCreateSheet_(postsSheetName_(accountName));
  const last = sh.getLastRow();
  const set = {};
  if (last < 2) return set;
  const values = sh.getRange(2, 1, last - 1, POST_HEADERS.length).getValues();
  values.forEach(r => {
    if (r[POST_COL.TYPE - 1] === '引用') {
      const id = extractTweetIdFromUrl_(r[POST_COL.QUOTE_URL - 1]);
      if (id) set[id] = true;
    }
  });
  return set;
}

function generateQuoteDraft_(accountName, knowledge, handle, tweet) {
  const system = `あなたはX(旧Twitter)の引用ポスト文を作るプロフェッショナルです。指定されたペルソナで、引用元投稿に対する付加価値ある一言コメントを作ってください。\n出力は厳密にJSONで {"text": "コメント"} の1要素のみ。140文字以内。`;
  const user = `# ペルソナ\n${knowledge.persona.tone || ''}\n得意トピック: ${knowledge.persona.topics || ''}\nNGワード: ${knowledge.persona.ng || 'なし'}\n\n# 引用元（${handle}）\n${tweet.text}\n\n# 指示\nこの投稿を引用ポストする際の、ペルソナに沿ったコメントを1つ作ってください。煽り・否定はNG。共感・追加情報・別視点の提示などポジティブに。`;
  const text = callLlm_(system, user, { account: accountName, kind: API_KIND.LLM_GENERATE, maxTokens: 400 });
  const parsed = parseJsonFromLlm_(text);
  return String(parsed.text || '');
}

function appendQuoteDraft_(accountName, text, sourceUrl) {
  const sh = getOrCreateSheet_(postsSheetName_(accountName));
  if (sh.getLastRow() === 0) {
    setHeaderRow_(sh, POST_HEADERS);
    sh.getRange(2, POST_COL.APPROVED, 200, 1).insertCheckboxes();
  }
  const now = new Date();
  const sched = new Date(now.getTime() + 60 * 60 * 1000);
  const row = [
    newId_(), '引用', fmtDate_(now), fmtDate_(sched), text, sourceUrl,
    false, POST_STATUS.DRAFT, '',
    '', '', '', '', '', ''
  ];
  sh.appendRow(row);
  sh.getRange(sh.getLastRow(), POST_COL.APPROVED).insertCheckboxes();
}


// ============================================================================
// 11. APIコスト記録・集計
// ============================================================================

function initializeCostsSheet_() {
  const sh = getOrCreateSheet_(SHEET.COSTS);
  if (sh.getLastRow() === 0) {
    setHeaderRow_(sh, COST_HEADERS);
  }
}

function recordCost_(account, kind, count, inTokens, outTokens, note) {
  const sh = getOrCreateSheet_(SHEET.COSTS);
  if (sh.getLastRow() === 0) setHeaderRow_(sh, COST_HEADERS);

  const prices = readUnitPrices_();
  const usd = computeUsd_(kind, count, inTokens, outTokens, prices);

  sh.appendRow([
    fmtDate_(new Date()),
    account || '',
    kind,
    count || 0,
    inTokens || 0,
    outTokens || 0,
    Number(usd.toFixed(6)),
    note || '',
  ]);
}

function readUnitPrices_() {
  const sh = getOrCreateSheet_(SHEET.SETTINGS);
  const data = sh.getDataRange().getValues();
  const map = {
    [API_KIND.X_POST]:           0.001,
    [API_KIND.X_METRICS]:        0.0005,
    [API_KIND.X_USER_TIMELINE]:  0.001,
    [API_KIND.X_USER_LOOKUP]:    0.0001,
    llm_in_per_1k:  0.003,
    llm_out_per_1k: 0.015,
    jpy_rate: 155,
  };
  for (let i = 0; i < data.length; i++) {
    const a = String(data[i][0] || '');
    const v = Number(data[i][1]);
    if (isNaN(v)) continue;
    if (a === 'X 投稿API（POST）') map[API_KIND.X_POST] = v;
    else if (a === 'X メトリクス取得') map[API_KIND.X_METRICS] = v;
    else if (a === 'X ユーザータイムライン取得') map[API_KIND.X_USER_TIMELINE] = v;
    else if (a === 'X ユーザールックアップ') map[API_KIND.X_USER_LOOKUP] = v;
    else if (a.indexOf('LLM 入力') === 0) map.llm_in_per_1k = v;
    else if (a.indexOf('LLM 出力') === 0) map.llm_out_per_1k = v;
    else if (a === 'USD/JPY換算レート') map.jpy_rate = v;
  }
  return map;
}

function computeUsd_(kind, count, inTok, outTok, prices) {
  switch (kind) {
    case API_KIND.X_POST:           return (count || 0) * (prices[API_KIND.X_POST] || 0);
    case API_KIND.X_METRICS:        return (count || 0) * (prices[API_KIND.X_METRICS] || 0);
    case API_KIND.X_USER_TIMELINE:  return (count || 0) * (prices[API_KIND.X_USER_TIMELINE] || 0);
    case API_KIND.X_USER_LOOKUP:    return (count || 0) * (prices[API_KIND.X_USER_LOOKUP] || 0);
    case API_KIND.LLM_GENERATE:
    case API_KIND.LLM_ANALYZE:
      return ((inTok || 0) / 1000) * (prices.llm_in_per_1k || 0)
           + ((outTok || 0) / 1000) * (prices.llm_out_per_1k || 0);
    default: return 0;
  }
}

function refreshCostReport() {
  const sh = getOrCreateSheet_(SHEET.SETTINGS);
  if (sh.getLastRow() === 0) initializeSettingsSheet_();

  const prices = readUnitPrices_();
  const jpyRate = prices.jpy_rate || 155;

  const costSheet = getOrCreateSheet_(SHEET.COSTS);
  const last = costSheet.getLastRow();
  const monthKey = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM');

  const totals = {
    [API_KIND.X_POST]:           { count: 0, inT: 0, outT: 0, usd: 0 },
    [API_KIND.X_METRICS]:        { count: 0, inT: 0, outT: 0, usd: 0 },
    [API_KIND.X_USER_TIMELINE]:  { count: 0, inT: 0, outT: 0, usd: 0 },
    [API_KIND.X_USER_LOOKUP]:    { count: 0, inT: 0, outT: 0, usd: 0 },
    [API_KIND.LLM_GENERATE]:     { count: 0, inT: 0, outT: 0, usd: 0 },
    [API_KIND.LLM_ANALYZE]:      { count: 0, inT: 0, outT: 0, usd: 0 },
  };

  if (last >= 2) {
    const data = costSheet.getRange(2, 1, last - 1, COST_HEADERS.length).getValues();
    data.forEach(r => {
      const ts = String(r[COST_COL.TIMESTAMP - 1]);
      if (ts.indexOf(monthKey) !== 0) return;
      const kind = r[COST_COL.KIND - 1];
      if (!totals[kind]) return;
      totals[kind].count += Number(r[COST_COL.COUNT - 1]) || 0;
      totals[kind].inT   += Number(r[COST_COL.INPUT_TOKENS - 1]) || 0;
      totals[kind].outT  += Number(r[COST_COL.OUTPUT_TOKENS - 1]) || 0;
      totals[kind].usd   += Number(r[COST_COL.USD - 1]) || 0;
    });
  }

  const data = sh.getDataRange().getValues();
  let usageStart = -1;
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === 'API種別' && String(data[i][1]) === '回数') {
      usageStart = i + 2; break;
    }
  }
  if (usageStart < 0) return;

  const order = [
    [API_KIND.X_POST,          'X 投稿API'],
    [API_KIND.X_METRICS,       'X メトリクス取得'],
    [API_KIND.X_USER_TIMELINE, 'X ユーザータイムライン'],
    [API_KIND.X_USER_LOOKUP,   'X ユーザールックアップ'],
    [API_KIND.LLM_GENERATE,    'LLM 生成'],
    [API_KIND.LLM_ANALYZE,     'LLM 分析'],
  ];

  let totalUsd = 0;
  order.forEach(([kind, label], idx) => {
    const t = totals[kind];
    const jpy = t.usd * jpyRate;
    sh.getRange(usageStart + idx, 1, 1, 6).setValues([[
      label, t.count, t.inT, t.outT, Number(t.usd.toFixed(4)), Math.round(jpy)
    ]]);
    totalUsd += t.usd;
  });
  const totalRow = usageStart + order.length;
  sh.getRange(totalRow, 1, 1, 6).setValues([[
    '合計',
    order.reduce((s, [k]) => s + totals[k].count, 0),
    order.reduce((s, [k]) => s + totals[k].inT, 0),
    order.reduce((s, [k]) => s + totals[k].outT, 0),
    Number(totalUsd.toFixed(4)),
    Math.round(totalUsd * jpyRate),
  ]]);

  const now = new Date();
  const startOfMonth = new Date(now.getFullYear(), now.getMonth(), 1);
  const daysElapsed = Math.max(1, Math.ceil((now - startOfMonth) / (24 * 3600 * 1000)));
  const daysInMonth = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
  const projectedUsd = totalUsd / daysElapsed * daysInMonth;
  const projectedJpy = projectedUsd * jpyRate;

  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === '想定USD' && i > totalRow) {
      sh.getRange(i + 1, 2).setValue(Number(projectedUsd.toFixed(2)));
      sh.getRange(i + 2, 2).setValue(Math.round(projectedJpy));
      break;
    }
  }
}


// ============================================================================
// 12. 日次トリガー
// ============================================================================

function installDailyTriggers() {
  removeAllTriggers();
  ScriptApp.newTrigger('dailyMorningJob').timeBased().atHour(7).everyDays(1).create();
  ScriptApp.newTrigger('postingTickJob').timeBased().everyMinutes(30).create();
  SpreadsheetApp.getUi().alert('日次トリガーを設定しました（朝7時に分析・生成、30分ごとに投稿チェック）');
}

function removeAllTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
}

function dailyMorningJob() {
  try {
    logInfo_('日次バッチ開始');
    updateMetricsAll_silent_();
    updateLearningSummaryAll_silent_();
    generateDraftsAll_silent_();
    runBenchmarkAll_silent_();
    refreshCostReport();
    logInfo_('日次バッチ完了');
  } catch (err) {
    logError_('日次バッチ失敗', { error: String(err) });
  }
}

function postingTickJob() {
  const accounts = listAccountNames_();
  accounts.forEach(acc => {
    if (!acc.name) return;
    try { postApprovedForAccount_(acc.name, acc.autoMode); }
    catch (err) { logError_('定期投稿失敗', { account: acc.name, error: String(err) }); }
  });
  refreshCostReport();
}

function updateMetricsAll_silent_() {
  listAccountNames_().forEach(acc => {
    if (!acc.name) return;
    try { updateMetricsForAccount_(acc.name); }
    catch (err) { logError_('メトリクス更新失敗', { account: acc.name, error: String(err) }); }
  });
}
function updateLearningSummaryAll_silent_() {
  listAccountNames_().forEach(acc => {
    if (!acc.name) return;
    try { updateLearningSummary_(acc.name); }
    catch (err) { logError_('学習サマリ失敗', { account: acc.name, error: String(err) }); }
  });
}
function generateDraftsAll_silent_() {
  const n = Number(getCommonSetting_('1日の自動下書き生成数')) || 3;
  listAccountNames_().forEach(acc => {
    if (!acc.name) return;
    try {
      const drafts = generateDrafts_(acc.name, n);
      appendDraftsToSheet_(acc.name, drafts);
    } catch (err) { logError_('下書き生成失敗', { account: acc.name, error: String(err) }); }
  });
}
function runBenchmarkAll_silent_() {
  listAccountNames_().forEach(acc => {
    if (!acc.name) return;
    try { runBenchmarkForAccount_(acc.name); }
    catch (err) { logError_('ベンチマーク失敗', { account: acc.name, error: String(err) }); }
  });
}
