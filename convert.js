// Converts the document (or the selection) in Word, word by word, so every word keeps its formatting.
// Uses Word API 1.3: Range.getTextRanges, expandTo, intersectWithOrNullObject.
(function (root) {
  const plan = root.LotinKirillPlan || (typeof require === 'function' ? require('./plan.js') : null);

  const CHUNK = 60; // paragraphs per round trip to Word; Word on the web limits how much one sync may carry
  const HEADER_TYPES = ['Primary', 'FirstPage', 'EvenPages'];

  // Every paragraph of the main text, as a range without its paragraph mark.
  async function bodyUnits(context, body) {
    const paragraphs = body.paragraphs;
    paragraphs.load('items');
    await context.sync();
    return paragraphs.items.map((p) => p.getRange('Content'));
  }

  // Paragraphs of headers and footers (one batch, so a header linked to the previous section, which shows up
  // twice, is still converted only once), then of footnotes and endnotes.
  async function extraUnits(context, Word) {
    const bodies = [];
    const noteBodies = [];
    const sections = context.document.sections;
    sections.load('items');
    await context.sync();
    for (const section of sections.items) {
      for (const type of HEADER_TYPES) bodies.push(section.getHeader(type), section.getFooter(type));
    }
    const notes = [];
    if (Word.isSetSupported('WordApi', '1.5')) {
      notes.push(context.document.body.footnotes, context.document.body.endnotes);
      for (const n of notes) n.load('items');
      await context.sync();
      for (const n of notes) for (const note of n.items) noteBodies.push(note.body);
    }
    const paragraphsOf = (list) =>
      list.map((b) => {
        const ps = b.paragraphs;
        ps.load('items');
        return ps;
      });
    const headerParagraphs = paragraphsOf(bodies);
    const noteParagraphs = paragraphsOf(noteBodies);
    await context.sync();
    const ranges = (lists) => lists.flatMap((ps) => ps.items.map((p) => p.getRange('Content')));
    return { headers: ranges(headerParagraphs), notes: ranges(noteParagraphs) };
  }

  async function selectionUnits(context) {
    const selection = context.document.getSelection();
    selection.load('text');
    const paragraphs = selection.paragraphs;
    paragraphs.load('items');
    await context.sync();
    if (!selection.text.trim()) return null;
    const parts = paragraphs.items.map((p) => {
      const part = p.getRange('Content').intersectWithOrNullObject(selection);
      part.load('isNullObject');
      return part;
    });
    await context.sync();
    return parts.filter((part) => !part.isNullObject);
  }

  // Loads the words of every range in `units`, then replaces the ones that change.
  async function convertUnits(context, units, convert, counts) {
    const tokenLists = units.map((unit) => {
      const tokens = unit.getTextRanges([' '], false);
      tokens.load('text');
      return tokens;
    });
    const pictureLists = units.map((unit) => {
      const pictures = unit.inlinePictures;
      pictures.load('items');
      return pictures;
    });
    await context.sync();

    // A word glued to a picture would lose the picture when replaced, so find those words and leave them alone.
    const wordPictures = new Map();
    units.forEach((_, u) => {
      if (!pictureLists[u].items.length) return;
      tokenLists[u].items.forEach((token, k) => {
        const pictures = token.inlinePictures;
        pictures.load('items');
        wordPictures.set(u + ':' + k, pictures);
      });
    });
    if (wordPictures.size) await context.sync();

    units.forEach((_, u) => {
      const tokens = tokenLists[u].items;
      if (!tokens.length) return;
      const texts = tokens.map((t) => t.text);
      for (const edit of plan.planReplacements(texts, convert)) {
        let safe = plan.isSafeToReplace(edit.text);
        for (let k = edit.start; k <= edit.end && safe; k++) {
          const pictures = wordPictures.get(u + ':' + k);
          if (!plan.isSafeToReplace(texts[k]) || (pictures && pictures.items.length)) safe = false;
        }
        if (!safe) {
          counts.skipped++;
          continue;
        }
        const range = edit.start === edit.end ? tokens[edit.start] : tokens[edit.start].expandTo(tokens[edit.end]);
        range.insertText(edit.text, 'Replace');
        counts.changed++;
      }
    });
    await context.sync();
  }

  // options: { scope: 'document' | 'selection', convert: (text) => text, onProgress: (done, total) => void }
  // Returns { changed, skipped } or { empty: true } when the selection is empty.
  async function convertInWord(Word, options) {
    const { scope, convert, onProgress = () => {} } = options;
    return Word.run(async (context) => {
      const counts = { changed: 0, skipped: 0 };
      if (scope === 'selection') {
        const units = await selectionUnits(context);
        if (!units) return { empty: true };
        for (let c = 0; c < units.length; c += CHUNK) {
          await convertUnits(context, units.slice(c, c + CHUNK), convert, counts);
          onProgress(Math.min(c + CHUNK, units.length), units.length);
        }
        return counts;
      }
      const units = await bodyUnits(context, context.document.body);
      const total = units.length + 1;
      for (let c = 0; c < units.length; c += CHUNK) {
        await convertUnits(context, units.slice(c, c + CHUNK), convert, counts);
        onProgress(Math.min(c + CHUNK, units.length), total);
      }
      const extra = await extraUnits(context, Word);
      if (extra.headers.length) await convertUnits(context, extra.headers, convert, counts);
      for (let c = 0; c < extra.notes.length; c += CHUNK) {
        await convertUnits(context, extra.notes.slice(c, c + CHUNK), convert, counts);
      }
      onProgress(total, total);
      return counts;
    });
  }

  const api = { convertInWord };
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.LotinKirillWord = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
