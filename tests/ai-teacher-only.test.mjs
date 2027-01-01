/**
 * 生成AI を呼ぶところのテスト。
 *
 * 守りたいのは 4 つです。
 *
 *   1. 児童のブラウザから関数の名前で直接呼ばれても、AI は動かないこと
 *   2. 所見の下書きで、氏名・ふりがな・メールアドレスを外へ送らないこと
 *   3. 提供が終わるモデル名や、これからのモデルでエラーになる設定を書かないこと
 *      （gemini-2.0-flash は 2026-06-01 に終わり、2026-12-30 まで失敗しつづけていました）
 *   4. うまくいかなかったわけが、先生に読める言葉で画面へ届くこと
 *
 * GAS のランタイムは手元で動かせないので、通信とシートだけを偽物に差しかえ、
 * Gemini.gs と code.gs をそのまま Node で実行します。外への通信はしません。
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const read = (f) => fs.readFileSync(path.join(ROOT, f), 'utf8');

const TEACHER = 'teacher@school.example';
const PUPIL = 'pupil@school.example';

/** 1 人ぶんの名簿と記録を持たせて読みこみます。answer は Gemini の返事の役です。 */
function load({ caller, answer }) {
  const sent = [];
  const sandbox = {
    console: { log() {}, warn() {}, error() {} },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (k === 'GEMINI_API_KEY' ? 'not-a-real-key' : null),
        setProperty() {},
      }),
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => caller }),
      getEffectiveUser: () => ({ getEmail: () => TEACHER }),
    },
    Utilities: { sleep() {} },
    UrlFetchApp: {
      fetch: (url, options) => {
        sent.push({ url, body: JSON.parse(options.payload) });
        const { code = 200, body } = answer();
        return { getResponseCode: () => code, getContentText: () => body, getAllHeaders: () => ({}) };
      },
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(read('Gemini.gs'), sandbox);
  vm.runInContext(read('code.gs'), sandbox);

  const roster = [
    ['studentId', 'name', 'ruby', 'deletedAt', 'email'],
    ['s1', '山田 あおい', 'やまだ あおい', '', PUPIL],
  ];
  sandbox.getDB = () => ({
    getSheetByName: () => ({ getDataRange: () => ({ getValues: () => roster }) }),
  });
  sandbox.getStudentPortfolio = () => [{
    title: '正直とは', inputType: 'SLIDER', date: '2026-12-01T00:00:00.000Z',
    before: { value: 20, text: 'まよう。' }, after: { value: 80, text: '正直に言うと、すっきりする。' },
  }];
  return { sandbox, sent };
}

const says = (text, finishReason = 'STOP') => () => ({
  body: JSON.stringify({ candidates: [{ content: { parts: [{ text }] }, finishReason }] }),
});

test('児童が関数の名前で直接呼んでも、AI は動かない', () => {
  const { sandbox, sent } = load({ caller: PUPIL, answer: says('所見です') });
  assert.throws(() => sandbox.generateObservation('s1'));
  assert.throws(() => sandbox.parseLessonPdf('JVBERi0='));
  assert.equal(sent.length, 0, '断る前に、外へ送っています');
});

test('所見の下書きでは、氏名・ふりがな・メールアドレスを送らない', () => {
  const { sandbox, sent } = load({ caller: TEACHER, answer: says('この児童は、よく考えました。') });
  const result = sandbox.generateObservation('s1');

  assert.equal(result.success, true);
  assert.equal(result.observation, 'この児童は、よく考えました。');
  const body = JSON.stringify(sent[0].body);
  assert.match(body, /すっきりする/, '記述が送られていないので、この検査は意味がありません');
  for (const secret of ['山田', 'あおい', 'やまだ', PUPIL]) {
    assert.equal(body.includes(secret), false, `${secret} を外へ送っています`);
  }
});

test('モデルの名前と設定が、これからも動く形になっている', () => {
  const { sandbox, sent } = load({ caller: TEACHER, answer: says('{"units":[]}') });
  sandbox.generateObservation('s1');
  sandbox.parseLessonPdf('JVBERi0=');

  assert.equal(sent.length, 2);
  for (const { url, body } of sent) {
    assert.match(url, /\/models\/gemini-flash-latest:/, '版を決め打ちすると、提供が終わった日から失敗します');
    const config = body.generationConfig || {};
    for (const key of ['temperature', 'topP', 'topK', 'top_p', 'top_k']) {
      assert.equal(key in config, false, `${key} は、これからのモデルでエラーになります`);
    }
  }
});

test('うまくいかなかったわけが、先生に読める言葉で届く', () => {
  const busy = () => ({ code: 429, body: '{}' });
  for (const [what, answer] of [['混みあい', busy], ['空の返事', says('', 'MAX_TOKENS')]]) {
    const { sandbox } = load({ caller: TEACHER, answer });
    for (const result of [sandbox.generateObservation('s1'), sandbox.parseLessonPdf('JVBERi0=')]) {
      assert.equal(result.success, false);
      assert.match(result.error, /^(所見を作れませんでした|指導案を読み取れませんでした)。AI/, what);
      assert.doesNotMatch(result.error, /Error:|AI_[A-Z]+/, '機械向けの印が、先生の画面に出ます');
    }
  }
});
