// node tests/run.cjs
// 1. planReplacements against the real library: word-by-word edits must give the same text as converting the
//    whole paragraph at once.
// 2. convert.js against a small fake of the Word API that, like Word, only fills in loaded values on sync().
const assert = require('node:assert/strict');
const path = require('node:path');
const lk = require('./load-library.cjs')(path.join(__dirname, '..', 'lib'));
const { planReplacements, isSafeToReplace } = require('../plan.js');
const { convertInWord } = require('../convert.js');

const t = lk.createTransliterator({ exceptions: lk.exceptions });
const conv = (from, to) => (s) => t.transliterate(s, { from, to });
const words = (s) => s.match(/[^ ]* */g).filter(Boolean); // like getTextRanges([' '], false)

function applyPlan(texts, convert) {
  const out = texts.slice();
  for (const e of planReplacements(texts, convert).reverse()) out.splice(e.start, e.end - e.start + 1, e.text);
  return out.join('');
}

let passed = 0;
function test(name, fn) {
  return Promise.resolve(fn()).then(() => {
    passed++;
    console.log('ok   ' + name);
  });
}

const samples = [
  ['auto', 'cyrillic', 'Salom, dunyo! 25-mart kuni Toshkentga bordik.'],
  ['auto', 'cyrillic', 'SHAHAR va QISHLOQ, litsey, oktabr oyida 1990-yillar'],
  ['cyrillic', 'latin1995', 'Тошкент 25 март куни, 1991 йил. ШАҲАР лицей октябрь'],
  ['cyrillic', 'latin2026', 'Ўзбекистон Республикаси  Ш Ч ЎҒИЛ  иккита   бўшлиқ'],
  ['latin1995', 'latin2026', 'Oʻzbekiston, gʻalaba, shahar, choy, maʼno https://google.com'],
  ['auto', 'latin1995', 'Toşkent çoy öqidim va Ташкент'],
  ['auto', 'cyrillic', '  boshida boʻsh joy\tva tab, oxirida ham  '],
];

(async () => {
  for (const [from, to, text] of samples) {
    await test(`plan ${from}→${to}: ${text.slice(0, 30)}`, () => {
      const c = conv(from, to);
      assert.equal(applyPlan(words(text), c), c(text));
    });
  }

  await test('plan merges "25 март" into one edit', () => {
    const edits = planReplacements(words('Kecha 25 март'), conv('cyrillic', 'latin1995'));
    assert.deepEqual(edits.at(-1), { start: 1, end: 2, text: '25-mart' });
  });

  await test('plan leaves unchanged words alone', () => {
    assert.deepEqual(planReplacements(words('123 , https://x.uz'), conv('auto', 'cyrillic')), []);
  });

  await test('isSafeToReplace', () => {
    assert.ok(isSafeToReplace('salom\t'));
    assert.ok(isSafeToReplace('salom\u000bdunyo'));
    assert.ok(!isSafeToReplace('salom\r'));
    assert.ok(!isSafeToReplace('a\u0001b'));
    assert.ok(!isSafeToReplace('a\u0013b'));
  });

  // ---- fake Word -------------------------------------------------------------------------------------------
  // A paragraph is a list of runs {text, bold}. A range points at run objects, so it survives edits around it.
  function makeWord(story, { selection, pictureRuns = new Set(), headers = [] } = {}) {
    const queue = [];
    const later = (fn) => queue.push(fn);
    const notLoaded = (obj, key) =>
      Object.defineProperty(obj, key, {
        configurable: true,
        get() {
          throw new Error(key + ' read before sync');
        },
      });
    const fill = (obj, key, value) => later(() => Object.defineProperty(obj, key, { value, configurable: true }));

    function rangeOf(para, first, last) {
      const r = {
        _para: para,
        _first: first,
        _last: last,
        get _runs() {
          const a = para.runs.indexOf(r._first);
          const b = para.runs.indexOf(r._last);
          return para.runs.slice(a, b + 1);
        },
        load(what) {
          if (what === 'text' || (what && what.includes && what.includes('text'))) fill(r, 'text', r._runs.map((x) => x.text).join(''));
          if (what === 'isNullObject') fill(r, 'isNullObject', false);
        },
        getTextRanges(marks, trim) {
          assert.deepEqual(marks, [' ']);
          assert.equal(trim, false);
          const coll = {
            load() {
              later(() => {
                const pieces = r._runs; // para() already splits runs at spaces
                // merge pieces into tokens ending in a space
                const items = [];
                let start = null;
                pieces.forEach((p, i) => {
                  if (start === null) start = p;
                  if (/ $/.test(p.text) || i === pieces.length - 1) {
                    const tok = rangeOf(para, start, p);
                    Object.defineProperty(tok, 'text', { value: tok._runs.map((x) => x.text).join(''), configurable: true });
                    items.push(tok);
                    start = null;
                  }
                });
                Object.defineProperty(coll, 'items', { value: items, configurable: true });
              });
            },
          };
          notLoaded(coll, 'items');
          return coll;
        },
        get inlinePictures() {
          const coll = {
            load() {
              later(() => Object.defineProperty(coll, 'items', { value: r._runs.filter((x) => pictureRuns.has(x)), configurable: true }));
            },
          };
          notLoaded(coll, 'items');
          return coll;
        },
        expandTo(other) {
          return rangeOf(para, r._first, other._last);
        },
        intersectWithOrNullObject() {
          return rangeOf(para, r._first, r._last);
        },
        insertText(text, where) {
          assert.equal(where, 'Replace');
          later(() => {
            const runs = r._runs;
            assert.ok(!runs.some((x) => pictureRuns.has(x)), 'replaced a range holding a picture');
            const run = { text, bold: runs[0].bold };
            para.runs.splice(para.runs.indexOf(r._first), runs.length, run);
            r._first = r._last = run;
          });
        },
      };
      notLoaded(r, 'text');
      return r;
    }

    const paraObj = (para) => ({ getRange: (loc) => (assert.equal(loc, 'Content'), rangeOf(para, para.runs[0], para.runs.at(-1))) });
    const collection = (getItems) => {
      const c = { load: () => later(() => Object.defineProperty(c, 'items', { value: getItems(), configurable: true })) };
      notLoaded(c, 'items');
      return c;
    };
    const bodyOf = (paras) => ({ get paragraphs() { return collection(() => paras.map(paraObj)); } });

    const context = {
      document: {
        body: bodyOf(story),
        sections: collection(() => [{ getHeader: (t) => bodyOf(t === 'Primary' ? headers : []), getFooter: () => bodyOf([]) }]),
        getSelection() {
          const sel = {
            load: () => fill(sel, 'text', selection ? 'x' : ''),
            get paragraphs() {
              return collection(() => (selection || []).map(paraObj));
            },
          };
          notLoaded(sel, 'text');
          return sel;
        },
      },
      async sync() {
        while (queue.length) queue.shift()();
      },
    };
    const Word = { run: (fn) => fn(context), isSetSupported: () => false };
    return Word;
  }
  // Runs are split at spaces up front, as Word keeps formatting per character and tokens never cut a run.
  const para = (...runs) => ({ runs: runs.flatMap(([text, bold = false]) => words(text).map((w) => ({ text: w, bold }))) });
  const textOf = (p) => p.runs.map((r) => r.text).join('');

  await test('Word: whole document keeps bold words bold', async () => {
    const doc = [para(['Salom, ', false], ['aziz', true], [' dunyo! 25-mart kuni', false]), para(['litsey', false])];
    const header = [para(['Toshkent shahri'])];
    const result = await convertInWord(makeWord(doc, { headers: header }), { scope: 'document', convert: conv('auto', 'cyrillic') });
    assert.equal(textOf(doc[0]), 'Салом, азиз дунё! 25 март куни');
    assert.equal(textOf(doc[1]), 'лицей');
    assert.equal(textOf(header[0]), 'Тошкент шаҳри');
    assert.deepEqual(doc[0].runs.filter((r) => r.bold).map((r) => r.text), ['азиз ']); // the space after takes the word's formatting
    assert.equal(result.skipped, 0);
    assert.ok(result.changed > 0);
  });

  await test('Word: merges "25 март" across two words', async () => {
    const doc = [para(['Kecha 25 март'])];
    await convertInWord(makeWord(doc), { scope: 'document', convert: conv('auto', 'latin1995') });
    assert.equal(textOf(doc[0]), 'Kecha 25-mart');
  });

  await test('Word: a word glued to a picture is skipped, the picture stays', async () => {
    const doc = [para(['rasm', false], ['salom ', false], ['dunyo'])];
    const pic = doc[0].runs[0];
    const result = await convertInWord(makeWord(doc, { pictureRuns: new Set([pic]) }), { scope: 'document', convert: conv('auto', 'cyrillic') });
    assert.ok(doc[0].runs.includes(pic));
    assert.equal(result.skipped, 1);
    assert.match(textOf(doc[0]), /дунё$/);
  });

  await test('Word: empty selection says so', async () => {
    const result = await convertInWord(makeWord([para(['salom'])]), { scope: 'selection', convert: conv('auto', 'cyrillic') });
    assert.deepEqual(result, { empty: true });
  });

  await test('Word: selection converts only selected paragraphs', async () => {
    const doc = [para(['salom']), para(['dunyo'])];
    await convertInWord(makeWord(doc, { selection: [doc[1]] }), { scope: 'selection', convert: conv('auto', 'cyrillic') });
    assert.deepEqual(doc.map(textOf), ['salom', 'дунё']);
  });

  await test('Word: 200 paragraphs go through in chunks', async () => {
    const doc = Array.from({ length: 200 }, (_, i) => para(['shahar ' + i]));
    const seen = [];
    await convertInWord(makeWord(doc), { scope: 'document', convert: conv('auto', 'cyrillic'), onProgress: (d, n) => seen.push([d, n]) });
    assert.ok(doc.every((p, i) => textOf(p) === 'шаҳар ' + i));
    assert.deepEqual(seen.at(-1), [201, 201]);
  });

  console.log(`\n${passed} passed`);
})().catch((e) => {
  console.error(e);
  process.exit(1);
});
