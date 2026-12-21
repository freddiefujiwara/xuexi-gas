// xuexi-gas: 中国語レッスン復習アプリ /xuexi のデータAPI。
// 正本は Google Sheets「xuexi」(cards / drills / words の3タブ)。
// 学習記録は端末ローカル保存に移行済みで、このAPIでは扱わない。
// スプレッドシートIDはスクリプトプロパティ SPREADSHEET_ID から読む(コードに直書きしない)。
// データはセクション別に CacheService へ6時間キャッシュし、1時間ごとの
// トリガー（preCacheXuexi）が温め直す。?type=cards|drills|words で単独取得も可。

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}

function rowsToObjects(values) {
  if (!Array.isArray(values) || values.length < 2) return [];
  const headers = values[0];
  if (!Array.isArray(headers)) return [];
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!Array.isArray(row)) continue;
    if (row.every((c) => c === '' || c === null || c === undefined)) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      obj[h] = row[idx] === undefined ? '' : row[idx];
    });
    out.push(obj);
  }
  return out;
}

function readSheetAsObjects(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  return rowsToObjects(values);
}

const PAYLOAD_TTL_SECONDS = 21600; // CacheService の上限（6時間）

function sectionCacheKey(name) {
  return 'section_v1_' + name;
}

function isSectionName(name) {
  return ['cards', 'drills', 'words'].indexOf(name) >= 0;
}

function openDataSpreadsheet() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('SPREADSHEET_ID is not set in script properties');
  return SpreadsheetApp.openById(id);
}

function readSection(name, forceRefresh) {
  const cache = CacheService.getScriptCache();
  const key = sectionCacheKey(name);
  if (!forceRefresh) {
    const cached = cache.get(key);
    if (cached) return JSON.parse(cached);
  }
  const rows = readSheetAsObjects(openDataSpreadsheet(), name);
  cache.put(key, JSON.stringify(rows), PAYLOAD_TTL_SECONDS);
  cache.put('sections_built_at', new Date().toISOString(), PAYLOAD_TTL_SECONDS);
  return rows;
}

function sectionsBuiltAt() {
  return CacheService.getScriptCache().get('sections_built_at') || new Date().toISOString();
}

function buildPayload(forceRefresh) {
  return {
    cards: readSection('cards', forceRefresh),
    drills: readSection('drills', forceRefresh),
    words: readSection('words', forceRefresh),
    generatedAt: sectionsBuiltAt(),
  };
}

// 1時間ごとのトリガーから呼ばれ、全セクションのキャッシュを温め直す。
function preCacheXuexi() {
  try {
    buildPayload(true);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

// キャッシュ温め直しのトリガーを（再）登録する。エディタから一度だけ手動実行する。
function setupCacheWarmer() {
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === 'preCacheXuexi') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('preCacheXuexi').timeBased().everyHours(1).create();
}

function doGet(e) {
  try {
    return doGetInner_(e);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function doGetInner_(e) {
  if (e && e.parameter && e.parameter.action === 'urlfetch_stats') {
    return jsonOut(urlFetchStatsResult_(e.parameter.token));
  }
  if (e && e.parameter && e.parameter.text) {
    return jsonOut(handleTts(e.parameter.text));
  }
  const type = e && e.parameter && e.parameter.type;
  let payload;
  if (isSectionName(type)) {
    payload = { generatedAt: sectionsBuiltAt() };
    payload[type] = readSection(type, false);
  } else {
    payload = buildPayload(false);
  }
  return jsonOut(payload);
}

// --- 発音音声（Google翻訳TTSを GAS 経由で base64 JSON 返却。/music の music-gas と同方式） ---

function buildTtsUrl(text) {
  return (
    'https://translate.google.com/translate_tts?ie=UTF-8&client=tw-ob&tl=zh-CN&q=' +
    encodeURIComponent(text)
  );
}

function ttsCacheKey(text) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    text,
    Utilities.Charset.UTF_8
  );
  return (
    'tts_' +
    digest
      .map((b) => ('0' + (b & 0xff).toString(16)).slice(-2))
      .join('')
  );
}

function fetchTtsAudio(text) {
  const cache = CacheService.getScriptCache();
  const key = ttsCacheKey(text);
  const cached = cache.get(key);
  if (cached) return cached;
  const res = meteredFetch_(buildTtsUrl(text), {
    muteHttpExceptions: true,
    headers: { 'User-Agent': 'Mozilla/5.0' },
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('TTS fetch failed: ' + res.getResponseCode());
  }
  const b64 = Utilities.base64Encode(res.getContent());
  if (b64.length < 90000) cache.put(key, b64, PAYLOAD_TTL_SECONDS);
  return b64;
}

function handleTts(text) {
  const trimmed = (typeof text === 'string' ? text : '').trim();
  if (!trimmed) return { ok: false, error: 'text is empty' };
  if (trimmed.length > 200) return { ok: false, error: 'text is too long' };
  try {
    return { ok: true, mimeType: 'audio/mpeg', audio: fetchTtsAudio(trimmed) };
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err) };
  }
}

// --- 疑問詞ドリルの自由回答を Groq で判定する ---
// Groq の呼び出しは既存のラッパー groq-gas（Web App）に委譲する。
// ラッパーの URL はスクリプトプロパティ GROQ_API_URL から読む。
// 未設定やAPI失敗時は ok:false を返し、フロント側は従来の自己判定にフォールバックする。

// 判定に使う Groq モデル（中国語の判定に強い qwen を指定する）。
// ラッパー（ai-gas）側の許可リストに含まれるモデルだけが有効で、
// それ以外を指定してもラッパー側の既定にフォールバックする。
const JUDGE_MODEL = 'qwen/qwen3.8-27b';

function buildJudgePrompt(input) {
  return [
    'あなたは中国語教師です。学習者が疑問詞ドリルの質問に中国語で答えました。',
    '模範解答と比べて、意味と文法の観点で判定してください。',
    '',
    `質問：${input.question}`,
    `使うべき疑問詞：${input.qword}`,
    `模範解答：${input.expected}`,
    `学習者の回答：${input.answer}`,
    '',
    '判定基準：',
    '- correct：意味が正しく伝わり、文法もほぼ正しい',
    '- close：意味は伝わるが、不自然な言い回しや小さな誤りがある',
    '- wrong：意味が違う、疑問詞への答えになっていない、文法的に大きく崩れている',
    '',
    '出力は次のJSONだけにしてください（説明文やコードフェンスは付けない）：',
    '{"verdict":"correct","comment":"日本語で一言、良かった点や直す点を書く"}',
  ].join('\n');
}

function parseJudgeResponse(text) {
  if (typeof text !== 'string' || !text) return null;
  const start = text.indexOf('{');
  const end = text.lastIndexOf('}');
  if (start < 0 || end <= start) return null;
  let obj = null;
  try {
    obj = JSON.parse(text.slice(start, end + 1));
  } catch (e) {
    return null;
  }
  if (!obj || ['correct', 'close', 'wrong'].indexOf(obj.verdict) < 0) return null;
  // comment はモデルの出力テキストが前提。文字列と数値だけを文字列化し、
  // オブジェクトや配列（"[object Object]" や "a,b" が漏れる）や
  // 文字列化できない値は空文字として扱う。
  const rawComment = obj.comment;
  const comment =
    typeof rawComment === 'string'
      ? rawComment
      : typeof rawComment === 'number'
        ? String(rawComment)
        : '';
  return { verdict: obj.verdict, comment };
}

function judgeViaWrapper(input, wrapperUrl) {
  // The judge prompt is far beyond UrlFetchApp's URL length limit when
  // URL-encoded, so send it in the POST body (groq-gas doPost).
  const payload = { p: buildJudgePrompt(input), model: JUDGE_MODEL };
  // groq-gas requires the shared token from the GROQ_GAS_TOKEN script
  // property; send it when configured.
  const token = PropertiesService.getScriptProperties().getProperty('GROQ_GAS_TOKEN');
  if (token) {
    payload.token = token;
  }
  const res = meteredFetch_(wrapperUrl, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) return null;
  let body = null;
  try {
    body = JSON.parse(res.getContentText());
  } catch (e) {
    return null;
  }
  if (!body || !body.answer) return null;
  return parseJudgeResponse(body.answer);
}

function doPost(e) {
  try {
    return doPostInner_(e);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function doPostInner_(e) {
  let result;
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action === 'urlfetch_stats') {
      return jsonOut(urlFetchStatsResult_(body.token));
    }
    const input = {
      question: String(body.question || ''),
      qword: String(body.qword || ''),
      expected: String(body.expected || ''),
      answer: String(body.answer || ''),
    };
    // Every field is capped: this endpoint is anonymous (the frontend is
    // public), so an uncapped question/expected would let anyone inflate
    // the Groq prompt — and the owner's quota — at will. Legit lesson
    // content is far below these limits.
    if (
      !input.question ||
      !input.expected ||
      !input.answer ||
      input.question.length > 1000 ||
      input.qword.length > 50 ||
      input.expected.length > 500 ||
      input.answer.length > 500
    ) {
      result = { ok: false, reason: 'bad_request' };
    } else {
      const wrapperUrl = PropertiesService.getScriptProperties().getProperty('GROQ_API_URL');
      if (!wrapperUrl) {
        result = { ok: false, reason: 'no_wrapper' };
      } else {
        const judged = judgeViaWrapper(input, wrapperUrl);
        result = judged
          ? { ok: true, verdict: judged.verdict, comment: judged.comment }
          : { ok: false, reason: 'api_error' };
      }
    }
  } catch (err) {
    result = { ok: false, reason: 'bad_request' };
  }
  return jsonOut(result);
}

// This app has no owner sign-in (the frontend is public), so the
// UrlFetch counts require the URLFETCH_STATS_TOKEN script property:
// the request token must match it exactly, and an unset property
// fails closed. No unauthenticated read.
function urlFetchStatsResult_(token) {
  const expected = PropertiesService.getScriptProperties().getProperty('URLFETCH_STATS_TOKEN');
  if (!expected || typeof token !== 'string' || token !== expected) {
    return { ok: false, error: 'unauthorized' };
  }
  return { ok: true, counts: urlFetchStats_() };
}

export { rowsToObjects, buildJudgePrompt, parseJudgeResponse, buildTtsUrl, sectionCacheKey, isSectionName, urlFetchPacificDate_, recordUrlFetch_, flushUrlFetchCount_, flushUrlFetchCountAtExit_, meteredFetch_, meteredFetchAll_, urlFetchStats_ };

// --- UrlFetch usage meter ---
// Counts UrlFetchApp.fetch/fetchAll per Pacific-time day in script
// properties (urlfetch_count_YYYY-MM-DD, 14 days kept). Counts are
// accumulated in execution memory (pending) and flushed to script
// properties only when pending reaches 50, when a fetch happens at
// least 10 seconds after the first pending count and pending is at
// least 20, before the stats are read (regardless of the pending
// count), or at the exit of a main entry point when pending is at
// least 20 (flushUrlFetchCountAtExit_ in a finally block).
// Best-effort, deliberately under-counting: an execution that ends
// with fewer than 20 pending fetches drops them instead of writing
// script properties, so a single-fetch execution never pays a
// property read/write for metering, and a flush that cannot take
// the script lock promptly drops its count too. The totals are
// therefore a lower bound, most visibly for apps made of many small
// executions; they exist to find the heavy UrlFetch consumers, not
// as exact accounting. One flush is one getProperty + one
// setProperty for the day key (plus pruning of day keys older than
// 14 days), taken under LockService.getScriptLock() so concurrent
// executions cannot overwrite each other's increment. Metering
// failures are swallowed and never block the real request. Reading
// the counts (action=urlfetch_stats) is wired inside each app's
// owner authentication; there is no unauthenticated stats response
// here.
var urlFetchPending_ = 0;
var urlFetchPendingSince_ = 0;
var urlFetchPendingDate_ = '';
function urlFetchPacificDate_(date) {
  date = date || new Date();
  try {
    if (typeof Utilities !== 'undefined' && Utilities && Utilities.formatDate) {
      return Utilities.formatDate(date, 'America/Los_Angeles', 'yyyy-MM-dd');
    }
  } catch (e) { /* fall through */ }
  var parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(date);
  var part = function (t) { return parts.find(function (p) { return p.type === t; }).value; };
  return part('year') + '-' + part('month') + '-' + part('day');
}
function flushUrlFetchCount_() {
  var lock = null;
  try {
    if (!urlFetchPending_) return;
    var n = urlFetchPending_;
    var date = urlFetchPendingDate_;
    urlFetchPending_ = 0;
    urlFetchPendingSince_ = 0;
    urlFetchPendingDate_ = '';
    if (typeof LockService !== 'undefined' && LockService) {
      lock = LockService.getScriptLock();
      // Short wait only: metering must not stall the real work, and
      // a count dropped here is part of the best-effort under-count
      // described above.
      if (!lock.tryLock(1000)) return;
    }
    try {
      var props = PropertiesService.getScriptProperties();
      var key = 'urlfetch_count_' + date;
      var current = parseInt(props.getProperty(key), 10);
      props.setProperty(key, String((isFinite(current) && current > 0 ? current : 0) + n));
      if (props.getProperties && props.deleteProperty) {
        var cutoffDate = new Date(date + 'T00:00:00Z');
        cutoffDate.setUTCDate(cutoffDate.getUTCDate() - 13);
        var cutoff = cutoffDate.toISOString().slice(0, 10);
        Object.keys(props.getProperties()).forEach(function (k) {
          var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
          if (m && m[1] < cutoff) props.deleteProperty(k);
        });
      }
    } finally {
      if (lock) lock.releaseLock();
    }
  } catch (e) { /* metering only */ }
}
function flushUrlFetchCountAtExit_() {
  if (urlFetchPending_ < 20) {
    // Drop small executions: no property read/write at exit (see
    // the under-counting note above).
    urlFetchPending_ = 0;
    urlFetchPendingSince_ = 0;
    urlFetchPendingDate_ = '';
    return;
  }
  flushUrlFetchCount_();
}
function recordUrlFetch_(count) {
  try {
    var n = Math.floor(Number(count == null ? 1 : count));
    if (!isFinite(n) || n <= 0) return;
    var now = Date.now();
    var today = urlFetchPacificDate_();
    if (urlFetchPending_ > 0 && urlFetchPendingDate_ !== today) {
      flushUrlFetchCount_();
    }
    if (urlFetchPending_ === 0) {
      urlFetchPendingSince_ = now;
      urlFetchPendingDate_ = today;
    }
    urlFetchPending_ += n;
    if (urlFetchPending_ >= 50 ||
        (urlFetchPending_ >= 20 && now - urlFetchPendingSince_ >= 10000)) {
      flushUrlFetchCount_();
    }
  } catch (e) { /* metering only */ }
}
function meteredFetch_() {
  recordUrlFetch_(1);
  return UrlFetchApp.fetch.apply(UrlFetchApp, arguments);
}
function meteredFetchAll_(requests) {
  recordUrlFetch_(requests && requests.length ? requests.length : 0);
  return UrlFetchApp.fetchAll(requests);
}
function urlFetchStats_() {
  flushUrlFetchCount_();
  var counts = {};
  try {
    var all = PropertiesService.getScriptProperties().getProperties();
    Object.keys(all).forEach(function (k) {
      var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
      if (m) counts[m[1]] = parseInt(all[k], 10) || 0;
    });
  } catch (e) { /* empty */ }
  return counts;
}
