// Decides which words of one paragraph to replace, and with what.
//
// Word gives us a paragraph as a list of word ranges ("Salom ", "dunyo!"). Replacing each word on its own keeps
// its formatting (bold, colour, font), but a few rules look across words: "25 март" becomes "25-mart", and the
// case of a short word follows its neighbours. So we convert the whole paragraph once, then walk the words and
// merge neighbours (up to `maxMerge`) until their conversion lines up with the whole-paragraph result.
(function (root) {
  function planReplacements(texts, convert, maxMerge) {
    maxMerge = maxMerge || 4;
    const full = convert(texts.join(''));
    const edits = [];
    let pos = 0; // where texts[i] starts in `full`; -1 once the two no longer line up
    let i = 0;
    while (i < texts.length) {
      let take = 1;
      let out = null;
      if (pos >= 0) {
        for (let k = 1; k <= Math.min(maxMerge, texts.length - i); k++) {
          const candidate = convert(texts.slice(i, i + k).join(''));
          const isLast = i + k === texts.length;
          if (full.startsWith(candidate, pos) && (!isLast || pos + candidate.length === full.length)) {
            take = k;
            out = candidate;
            break;
          }
        }
      }
      if (out === null) {
        out = convert(texts[i]);
        pos = -1;
      } else {
        pos += out.length;
      }
      if (out !== texts.slice(i, i + take).join('')) edits.push({ start: i, end: i + take - 1, text: out });
      i += take;
    }
    return edits;
  }

  // Characters Word uses for paragraph marks, cell ends, fields and objects. A word range holding one of them is
  // left alone, so the add-in never merges paragraphs or deletes a field. Tab and line break (\v) are fine.
  function isSafeToReplace(text) {
    return !/[\u0000-\u0008\u000a\u000c-\u001f]/.test(text);
  }

  const api = { planReplacements, isSafeToReplace };
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.LotinKirillPlan = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
