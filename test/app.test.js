import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

// dist/Code.gs 全体を、GAS グローバルのモックを引数として読み込む。
// 純粋関数だけを抜き出す main.test.js と違い、こちらは関数同士の呼び出し
// （doGet → readSection → readSheetAsObjects など）もそのまま動かせるので、
// 本番入口と GAS 依存層の検証に使う。
const code = readFileSync(new URL('../dist/Code.gs', import.meta.url), 'utf8');

const GLOBAL_NAMES = [
  'PropertiesService',
  'SpreadsheetApp',
  'CacheService',
  'ContentService',
  'UrlFetchApp',
  'Utilities',
  'ScriptApp',
  'LockService',
];

function loadApp(mocks) {
  const factory = new Function(
    ...GLOBAL_NAMES,
    `${code}\nreturn { doGet, doPost, readSection, readSheetAsObjects, buildPayload, sectionsBuiltAt, preCacheXuexi, setupCacheWarmer, handleTts, fetchTtsAudio, judgeViaWrapper, recordUrlFetch_, flushUrlFetchCount_, flushUrlFetchCountAtExit_, meteredFetch_, meteredFetchAll_, urlFetchStats_, urlFetchPacificDate_ };`
  );
  return factory(...GLOBAL_NAMES.map((name) => mocks[name]));
}

function makeMocks(overrides = {}) {
  const state = {
    properties: {
      SPREADSHEET_ID: 'test-spreadsheet-id',
      GROQ_API_URL: 'https://groq-wrapper.example/exec',
    },
    sheets: {
      cards: [
        ['id', 'zh', 'ja'],
        ['c001', '你好', 'こんにちは'],
      ],
      drills: [
        ['id', 'q'],
        ['d001', '你昨天工作了几个小时？'],
      ],
      words: [
        ['id', 'zh'],
        ['w001', '谢谢'],
      ],
    },
    cache: new Map(),
    sheetReads: {},
    fetchCalls: [],
    propertyWrites: [],
    fetchHandler: null,
    triggers: [],
    deletedTriggers: [],
    createdTriggers: [],
    lock: {
      tryResult: true,
      tryCalls: [],
      releaseCalls: 0,
      getError: null,
      tryError: null,
      releaseError: null,
    },
  };

  const mocks = {
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (key) => state.properties[key] ?? null,
        setProperty: (key, value) => {
          state.propertyWrites.push([key, String(value)]);
          state.properties[key] = String(value);
        },
        getProperties: () => ({ ...state.properties }),
        deleteProperty: (key) => { delete state.properties[key]; },
      }),
    },
    SpreadsheetApp: {
      openById: () => ({
        getSheetByName: (name) => {
          if (!state.sheets[name]) return null;
          return {
            getDataRange: () => ({
              getValues: () => {
                state.sheetReads[name] = (state.sheetReads[name] || 0) + 1;
                return state.sheets[name];
              },
            }),
          };
        },
      }),
    },
    CacheService: {
      getScriptCache: () => ({
        get: (key) => (state.cache.has(key) ? state.cache.get(key) : null),
        put: (key, value) => state.cache.set(key, String(value)),
      }),
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (content) => ({
        content,
        mimeType: null,
        setMimeType(mime) {
          this.mimeType = mime;
          return this;
        },
      }),
    },
    UrlFetchApp: {
      fetch: (url, options) => {
        state.fetchCalls.push({ url, options });
        const res = state.fetchHandler
          ? state.fetchHandler(url, options)
          : { code: 200, text: '', content: [] };
        return {
          getResponseCode: () => res.code,
          getContentText: () => res.text ?? '',
          getContent: () => res.content ?? [],
        };
      },
      fetchAll: (requests) => (requests || []).map(() => ({
        getResponseCode: () => 200,
        getContentText: () => '',
        getContent: () => [],
      })),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' },
      computeDigest: (algo, text) => {
        const s = String(text);
        return Array.from({ length: 32 }, (_, i) =>
          s.length ? s.charCodeAt(i % s.length) & 0xff : 0
        );
      },
      base64Encode: (bytes) => Buffer.from(bytes).toString('base64'),
    },
    ScriptApp: {
      getProjectTriggers: () => state.triggers,
      deleteTrigger: (trigger) => state.deletedTriggers.push(trigger),
      newTrigger: (handler) => {
        const record = { handler, hours: null };
        return {
          timeBased() {
            return this;
          },
          everyHours(hours) {
            record.hours = hours;
            return this;
          },
          create() {
            state.createdTriggers.push(record);
            return record;
          },
        };
      },
    },
  };

  mocks.LockService = {
    getScriptLock: () => {
      if (state.lock.getError) throw state.lock.getError;
      return {
        tryLock: (timeoutMs) => {
          state.lock.tryCalls.push(timeoutMs);
          if (state.lock.tryError) throw state.lock.tryError;
          return state.lock.tryResult;
        },
        releaseLock: () => {
          state.lock.releaseCalls += 1;
          if (state.lock.releaseError) throw state.lock.releaseError;
        },
      };
    },
  };
  if ('LockService' in overrides) {
    mocks.LockService = overrides.LockService;
  }

  return { state, mocks, app: loadApp(mocks) };
}

const parseOutput = (output) => JSON.parse(output.content);

// --- シート読み取りとセクションキャッシュ ---

test('readSheetAsObjects はシートを行オブジェクトに変換し、無いシートは空配列', () => {
  const { app, mocks } = makeMocks();
  const ss = mocks.SpreadsheetApp.openById('any');
  assert.deepEqual(app.readSheetAsObjects(ss, 'cards'), [
    { id: 'c001', zh: '你好', ja: 'こんにちは' },
  ]);
  assert.deepEqual(app.readSheetAsObjects(ss, 'unknown'), []);
});

test('readSection はシートを読んでキャッシュし、2回目は再読しない', () => {
  const { app, state } = makeMocks();
  const first = app.readSection('cards', false);
  const second = app.readSection('cards', false);
  assert.deepEqual(first, [{ id: 'c001', zh: '你好', ja: 'こんにちは' }]);
  assert.deepEqual(second, first);
  assert.equal(state.sheetReads.cards, 1);
  assert.ok(state.cache.has('section_v1_cards'));
  assert.ok(state.cache.has('sections_built_at'));
});

test('readSection は forceRefresh でキャッシュを無視して読み直す', () => {
  const { app, state } = makeMocks();
  app.readSection('cards', false);
  state.sheets.cards = [
    ['id', 'zh', 'ja'],
    ['c002', '再见', 'さようなら'],
  ];
  const refreshed = app.readSection('cards', true);
  assert.deepEqual(refreshed, [{ id: 'c002', zh: '再见', ja: 'さようなら' }]);
  assert.equal(state.sheetReads.cards, 2);
});

test('sectionsBuiltAt は保存済みの生成時刻を返し、無ければ現在時刻を返す', () => {
  const { app, state } = makeMocks();
  const fallback = app.sectionsBuiltAt();
  assert.ok(Math.abs(Date.parse(fallback) - Date.now()) < 5000);
  state.cache.set('sections_built_at', '2026-01-01T00:00:00.000Z');
  assert.equal(app.sectionsBuiltAt(), '2026-01-01T00:00:00.000Z');
});

test('buildPayload は3セクションと generatedAt を返す', () => {
  const { app } = makeMocks();
  const payload = app.buildPayload(false);
  assert.deepEqual(payload.cards, [{ id: 'c001', zh: '你好', ja: 'こんにちは' }]);
  assert.deepEqual(payload.drills, [{ id: 'd001', q: '你昨天工作了几个小时？' }]);
  assert.deepEqual(payload.words, [{ id: 'w001', zh: '谢谢' }]);
  assert.equal(typeof payload.generatedAt, 'string');
});

test('SPREADSHEET_ID 未設定なら readSection はエラーを投げる', () => {
  const { app, state } = makeMocks();
  delete state.properties.SPREADSHEET_ID;
  assert.throws(() => app.readSection('cards', false), /SPREADSHEET_ID is not set/);
});

test('preCacheXuexi は全セクションを強制再読してキャッシュを更新する', () => {
  const { app, state } = makeMocks();
  app.buildPayload(false);
  state.sheets.words = [
    ['id', 'zh'],
    ['w002', '请'],
  ];
  app.preCacheXuexi();
  assert.deepEqual(app.readSection('words', false), [{ id: 'w002', zh: '请' }]);
  assert.equal(state.sheetReads.cards, 2);
  assert.equal(state.sheetReads.drills, 2);
  assert.equal(state.sheetReads.words, 2);
});

// --- doGet ---

test('doGet はパラメータ無しで全セクションを JSON で返す', () => {
  const { app } = makeMocks();
  const output = app.doGet({ parameter: {} });
  assert.equal(output.mimeType, 'application/json');
  const payload = parseOutput(output);
  assert.deepEqual(payload.cards, [{ id: 'c001', zh: '你好', ja: 'こんにちは' }]);
  assert.deepEqual(payload.drills, [{ id: 'd001', q: '你昨天工作了几个小时？' }]);
  assert.deepEqual(payload.words, [{ id: 'w001', zh: '谢谢' }]);
  assert.equal(typeof payload.generatedAt, 'string');
});

test('doGet は type 指定でそのセクションだけを返す', () => {
  const { app } = makeMocks();
  const payload = parseOutput(app.doGet({ parameter: { type: 'cards' } }));
  assert.deepEqual(payload.cards, [{ id: 'c001', zh: '你好', ja: 'こんにちは' }]);
  assert.equal(payload.drills, undefined);
  assert.equal(payload.words, undefined);
  assert.equal(typeof payload.generatedAt, 'string');
});

test('doGet は未知の type では全ペイロードにフォールバックする', () => {
  const { app } = makeMocks();
  const payload = parseOutput(app.doGet({ parameter: { type: 'bogus' } }));
  assert.ok(payload.cards);
  assert.ok(payload.drills);
  assert.ok(payload.words);
});

// --- TTS ---

test('doGet は text パラメータを TTS として処理する', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({ code: 200, content: [1, 2, 3] });
  const payload = parseOutput(app.doGet({ parameter: { text: ' 你好 ' } }));
  assert.deepEqual(payload, {
    ok: true,
    mimeType: 'audio/mpeg',
    audio: Buffer.from([1, 2, 3]).toString('base64'),
  });
  assert.equal(state.fetchCalls.length, 1);
  assert.ok(state.fetchCalls[0].url.startsWith('https://translate.google.com/translate_tts?'));
  assert.ok(state.fetchCalls[0].url.includes(`q=${encodeURIComponent('你好')}`));
});

test('handleTts は空白のみのテキストと長すぎるテキストを拒否する', () => {
  const { app, state } = makeMocks();
  assert.deepEqual(app.handleTts('   '), { ok: false, error: 'text is empty' });
  assert.deepEqual(app.handleTts('あ'.repeat(201)), {
    ok: false,
    error: 'text is too long',
  });
  assert.equal(state.fetchCalls.length, 0);
});

test('fetchTtsAudio は同じ文をキャッシュから返し、取得は1回だけ', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({ code: 200, content: [9, 8, 7] });
  const first = app.fetchTtsAudio('谢谢');
  const second = app.fetchTtsAudio('谢谢');
  assert.equal(first, Buffer.from([9, 8, 7]).toString('base64'));
  assert.equal(second, first);
  assert.equal(state.fetchCalls.length, 1);
});

test('fetchTtsAudio は大きな音声をキャッシュしない', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({ code: 200, content: new Array(70000).fill(7) });
  app.fetchTtsAudio('你好');
  app.fetchTtsAudio('你好');
  assert.equal(state.fetchCalls.length, 2);
});

test('handleTts は TTS 取得の失敗を ok:false で返す', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({ code: 503, text: 'down' });
  assert.deepEqual(app.handleTts('你好'), {
    ok: false,
    error: 'TTS fetch failed: 503',
  });
});

// --- doPost（Groq 判定） ---

const judgeBody = (overrides = {}) =>
  JSON.stringify({
    question: '你昨天工作了几个小时？',
    qword: '几',
    expected: '我昨天工作了八个小时。',
    answer: '我昨天工作八个小时。',
    ...overrides,
  });

test('doPost は不正な JSON ボディを bad_request にする', () => {
  const { app } = makeMocks();
  const payload = parseOutput(app.doPost({ postData: { contents: '{not json' } }));
  assert.deepEqual(payload, { ok: false, reason: 'bad_request' });
});

test('doPost は必須項目の欠落と長すぎる回答を bad_request にする', () => {
  const { app } = makeMocks();
  assert.deepEqual(
    parseOutput(app.doPost({ postData: { contents: judgeBody({ answer: '' }) } })),
    { ok: false, reason: 'bad_request' }
  );
  assert.deepEqual(
    parseOutput(app.doPost({ postData: { contents: judgeBody({ answer: 'a'.repeat(501) }) } })),
    { ok: false, reason: 'bad_request' }
  );
});

test('doPost は長すぎる質問・模範解答も bad_request にする', () => {
  const { app } = makeMocks();
  assert.deepEqual(
    parseOutput(app.doPost({ postData: { contents: judgeBody({ question: 'a'.repeat(1001) }) } })),
    { ok: false, reason: 'bad_request' }
  );
  assert.deepEqual(
    parseOutput(app.doPost({ postData: { contents: judgeBody({ expected: 'a'.repeat(501) }) } })),
    { ok: false, reason: 'bad_request' }
  );
});

test('doPost は GROQ_API_URL 未設定なら no_wrapper を返す', () => {
  const { app, state } = makeMocks();
  delete state.properties.GROQ_API_URL;
  const payload = parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.deepEqual(payload, { ok: false, reason: 'no_wrapper' });
  assert.equal(state.fetchCalls.length, 0);
});

test('doPost はラッパーの判定結果を ok:true で返す', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({
    code: 200,
    text: JSON.stringify({
      answer: '判定：{"verdict":"close","comment":"惜しい"}',
    }),
  });
  const payload = parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.deepEqual(payload, { ok: true, verdict: 'close', comment: '惜しい' });
  assert.equal(state.fetchCalls.length, 1);
  assert.equal(state.fetchCalls[0].url, 'https://groq-wrapper.example/exec');
  assert.equal(state.fetchCalls[0].options.method, 'post');
  const sent = JSON.parse(state.fetchCalls[0].options.payload);
  assert.ok(sent.p.includes('你昨天工作了几个小时？'));
  assert.ok(sent.p.includes('我昨天工作八个小时。'));
});

test('doPost は GROQ_GAS_TOKEN 設定時にトークンをラッパーへ送る', () => {
  const { app, state } = makeMocks();
  state.properties.GROQ_GAS_TOKEN = 'test-token';
  state.fetchHandler = () => ({
    code: 200,
    text: JSON.stringify({
      answer: '判定：{"verdict":"correct","comment":"良い"}',
    }),
  });
  const payload = parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.deepEqual(payload, { ok: true, verdict: 'correct', comment: '良い' });
  const sent = JSON.parse(state.fetchCalls[0].options.payload);
  assert.equal(sent.token, 'test-token');
});

test('doPost は判定リクエストに qwen モデルを指定して送る', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({
    code: 200,
    text: JSON.stringify({
      answer: '判定：{"verdict":"correct","comment":"良い"}',
    }),
  });
  const payload = parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.deepEqual(payload, { ok: true, verdict: 'correct', comment: '良い' });
  const sent = JSON.parse(state.fetchCalls[0].options.payload);
  assert.equal(sent.model, 'qwen/qwen3.8-27b');
});

test('doPost はラッパーの HTTP 失敗を api_error にする', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({ code: 500, text: 'error' });
  const payload = parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.deepEqual(payload, { ok: false, reason: 'api_error' });
});

test('doPost は answer の無いラッパー応答を api_error にする', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({ code: 200, text: JSON.stringify({ cached: true }) });
  const payload = parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.deepEqual(payload, { ok: false, reason: 'api_error' });
});

test('doPost は判定 JSON を含まない answer を api_error にする', () => {
  const { app, state } = makeMocks();
  state.fetchHandler = () => ({
    code: 200,
    text: JSON.stringify({ answer: '判定できませんでした' }),
  });
  const payload = parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.deepEqual(payload, { ok: false, reason: 'api_error' });
});

// --- キャッシュ温め直しトリガー ---

test('setupCacheWarmer は既存の preCacheXuexi トリガーだけを消して1時間ごとに作り直す', () => {
  const { app, state } = makeMocks();
  const warmer = { getHandlerFunction: () => 'preCacheXuexi' };
  const other = { getHandlerFunction: () => 'someOtherJob' };
  state.triggers = [warmer, other];
  app.setupCacheWarmer();
  assert.deepEqual(state.deletedTriggers, [warmer]);
  assert.deepEqual(state.createdTriggers, [{ handler: 'preCacheXuexi', hours: 1 }]);
});


// --- UrlFetch 計測（pending をメモリに貯めて flush） ---

function pacificToday() {
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit',
  }).formatToParts(new Date());
  const part = (type) => parts.find((x) => x.type === type).value;
  return `${part('year')}-${part('month')}-${part('day')}`;
}

test('計測は pending をメモリに貯め、flush で1回だけ書き込む', () => {
  const { app, state } = makeMocks();
  const key = `urlfetch_count_${pacificToday()}`;
  app.recordUrlFetch_(1);
  app.recordUrlFetch_(2);
  assert.equal(state.propertyWrites.length, 0);
  app.flushUrlFetchCount_();
  assert.deepEqual(state.propertyWrites, [[key, '3']]);
  app.flushUrlFetchCount_();
  assert.equal(state.propertyWrites.length, 1);
});

test('pending が50件に達したら flush する', () => {
  const { app, state } = makeMocks();
  app.recordUrlFetch_(49);
  assert.equal(state.propertyWrites.length, 0);
  app.recordUrlFetch_(1);
  assert.deepEqual(state.propertyWrites, [[`urlfetch_count_${pacificToday()}`, '50']]);
});

test('10秒経過後の flush は pending が20件以上のときだけ（未満は保持）', () => {
  const { app, state } = makeMocks();
  const realNow = Date.now;
  let nowMs = realNow();
  Date.now = () => nowMs;
  try {
    app.recordUrlFetch_(1);
    nowMs += 10000;
    app.recordUrlFetch_(1);
    // 10秒経過しても pending 2件では flush せず、捨てずに保持する
    assert.equal(state.propertyWrites.length, 0);
    app.recordUrlFetch_(17);
    assert.equal(state.propertyWrites.length, 0);
    app.recordUrlFetch_(1);
    assert.deepEqual(state.propertyWrites, [[`urlfetch_count_${pacificToday()}`, '20']]);
  } finally {
    Date.now = realNow;
  }
});

test('pending 20件でも10秒未満では flush しない', () => {
  const { app, state } = makeMocks();
  const realNow = Date.now;
  let nowMs = realNow();
  Date.now = () => nowMs;
  try {
    app.recordUrlFetch_(19);
    nowMs += 9999;
    app.recordUrlFetch_(1);
    assert.equal(state.propertyWrites.length, 0);
    nowMs += 1;
    app.recordUrlFetch_(1);
    assert.deepEqual(state.propertyWrites, [[`urlfetch_count_${pacificToday()}`, '21']]);
  } finally {
    Date.now = realNow;
  }
});

test('入口出口では20件未満を捨て（プロパティ読み書きなし）、20件を flush する', () => {
  const { app, state } = makeMocks();
  const key = `urlfetch_count_${pacificToday()}`;
  app.recordUrlFetch_(19);
  app.flushUrlFetchCountAtExit_();
  assert.equal(state.propertyWrites.length, 0);
  assert.equal(state.properties[key], undefined);
  // 捨てた分は後段の flush でも復活しない
  app.flushUrlFetchCount_();
  assert.equal(state.propertyWrites.length, 0);
  app.recordUrlFetch_(20);
  app.flushUrlFetchCountAtExit_();
  assert.deepEqual(state.propertyWrites, [[key, '20']]);
});

test('flush はスクリプトロック下で行い、取れなければ捨てる', () => {
  const { app, state } = makeMocks();
  const key = `urlfetch_count_${pacificToday()}`;
  app.recordUrlFetch_(3);
  app.flushUrlFetchCount_();
  assert.deepEqual(state.lock.tryCalls, [1000]);
  assert.equal(state.lock.releaseCalls, 1);
  assert.equal(state.properties[key], '3');

  state.lock.tryResult = false;
  app.recordUrlFetch_(2);
  app.flushUrlFetchCount_();
  // ロックが取れない分は捨てる: 書き込みも解放もしない
  assert.equal(state.properties[key], '3');
  assert.equal(state.lock.releaseCalls, 1);
  assert.equal(state.propertyWrites.length, 1);
  app.flushUrlFetchCount_();
  assert.equal(state.propertyWrites.length, 1);
});

test('LockService が無い・null でも flush できる', () => {
  for (const lockService of [undefined, null]) {
    const { app, state } = makeMocks({ LockService: lockService });
    app.recordUrlFetch_(1);
    app.flushUrlFetchCount_();
    assert.equal(state.properties[`urlfetch_count_${pacificToday()}`], '1');
  }
});

test('ロック取得・解放の失敗は握り潰し、二重計上しない', () => {
  const { app, state } = makeMocks();
  const key = `urlfetch_count_${pacificToday()}`;
  state.lock.getError = new Error('lock down');
  app.recordUrlFetch_(1);
  app.flushUrlFetchCount_();
  assert.equal(state.propertyWrites.length, 0);

  state.lock.getError = null;
  state.lock.tryError = new Error('tryLock down');
  app.recordUrlFetch_(1);
  app.flushUrlFetchCount_();
  assert.equal(state.propertyWrites.length, 0);

  state.lock.tryError = null;
  state.lock.releaseError = new Error('release down');
  app.recordUrlFetch_(1);
  app.flushUrlFetchCount_();
  assert.equal(state.properties[key], '1');
});

test('urlFetchStats_ は読み出し前に flush し、14日より古いキーを消す', () => {
  const { app, state } = makeMocks();
  const today = pacificToday();
  const old = new Date(`${today}T00:00:00Z`);
  old.setUTCDate(old.getUTCDate() - 20);
  const oldKey = `urlfetch_count_${old.toISOString().slice(0, 10)}`;
  state.properties[oldKey] = '7';
  state.properties[`urlfetch_count_${today}`] = '5';
  app.recordUrlFetch_(2);
  assert.deepEqual(app.urlFetchStats_(), { [today]: 7 });
  assert.equal(state.properties[oldKey], undefined);
});

test('meteredFetchAll はリクエスト数分を数える', () => {
  const { app, state } = makeMocks();
  assert.equal(app.meteredFetchAll_([{ url: 'a' }, { url: 'b' }]).length, 2);
  app.meteredFetchAll_([]);
  app.meteredFetchAll_(null);
  assert.equal(state.propertyWrites.length, 0);
  app.flushUrlFetchCount_();
  assert.deepEqual(state.propertyWrites, [[`urlfetch_count_${pacificToday()}`, '2']]);
});

test('urlfetch_stats は URLFETCH_STATS_TOKEN 一致時だけ読める（未設定は fail closed）', () => {
  const { app, state } = makeMocks();
  const today = pacificToday();
  state.properties[`urlfetch_count_${today}`] = '9';
  // 未設定: どんな token でも読めない
  assert.deepEqual(
    parseOutput(app.doGet({ parameter: { action: 'urlfetch_stats', token: 'anything' } })),
    { ok: false, error: 'unauthorized' }
  );
  state.properties.URLFETCH_STATS_TOKEN = 'stats-token';
  assert.deepEqual(
    parseOutput(app.doGet({ parameter: { action: 'urlfetch_stats' } })),
    { ok: false, error: 'unauthorized' }
  );
  assert.deepEqual(
    parseOutput(app.doGet({ parameter: { action: 'urlfetch_stats', token: 'wrong' } })),
    { ok: false, error: 'unauthorized' }
  );
  assert.deepEqual(
    parseOutput(app.doGet({ parameter: { action: 'urlfetch_stats', token: 'stats-token' } })),
    { ok: true, counts: { [today]: 9 } }
  );
  assert.deepEqual(
    parseOutput(app.doPost({
      postData: { contents: JSON.stringify({ action: 'urlfetch_stats' }) },
    })),
    { ok: false, error: 'unauthorized' }
  );
  assert.deepEqual(
    parseOutput(app.doPost({
      postData: { contents: JSON.stringify({ action: 'urlfetch_stats', token: 'stats-token' }) },
    })),
    { ok: true, counts: { [today]: 9 } }
  );
});

test('doGet（TTS）と doPost（判定）の出口では20件未満を捨て、20件以上を flush する', () => {
  const { app, state } = makeMocks();
  const key = `urlfetch_count_${pacificToday()}`;
  state.fetchHandler = () => ({ code: 200, content: [1, 2, 3], text: '{"answer":"{\\"verdict\\":\\"correct\\",\\"comment\\":\\"良い\\"}"}' });
  parseOutput(app.doGet({ parameter: { text: '你好' } }));
  assert.equal(state.properties[key], undefined);
  assert.equal(state.propertyWrites.length, 0);
  parseOutput(app.doPost({ postData: { contents: judgeBody() } }));
  assert.equal(state.properties[key], undefined);
  assert.equal(state.propertyWrites.length, 0);
  app.recordUrlFetch_(20);
  parseOutput(app.doGet({ parameter: { action: 'urlfetch_stats' } }));
  assert.equal(state.properties[key], '20');
});
