(function () {
  const $ = (id) => document.getElementById(id);
  const runButton = $('run');
  const status = $('status');
  const SETTINGS_KEY = 'lotin-kirill-word';

  function setStatus(text, kind) {
    status.textContent = text;
    status.className = kind || '';
  }

  function checked(name) {
    return document.querySelector('input[name="' + name + '"]:checked').value;
  }

  function loadSettings() {
    try {
      const s = JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}');
      if (s.to) document.querySelector('input[name="to"][value="' + s.to + '"]').checked = true;
      if (s.from) $('from').value = s.from;
      if (typeof s.exceptions === 'boolean') $('exceptions').checked = s.exceptions;
    } catch (_) {
      // Settings are a convenience; the defaults work without them.
    }
  }

  function saveSettings() {
    try {
      localStorage.setItem(
        SETTINGS_KEY,
        JSON.stringify({ to: checked('to'), from: $('from').value, exceptions: $('exceptions').checked }),
      );
    } catch (_) {}
  }

  async function run() {
    const to = checked('to');
    const from = $('from').value;
    if (from === to) {
      setStatus('Matn allaqachon shu alifboda. Boshqa alifboni tanlang.', 'error');
      return;
    }
    saveSettings();
    const transliterator = lotinKirill.createTransliterator(
      $('exceptions').checked ? { exceptions: lotinKirill.exceptions } : {},
    );
    const convert = (text) => transliterator.transliterate(text, { from, to });

    runButton.disabled = true;
    setStatus('Oʻgirilmoqda…');
    try {
      const result = await LotinKirillWord.convertInWord(Word, {
        scope: checked('scope'),
        convert,
        onProgress: (done, total) => setStatus('Oʻgirilmoqda… ' + Math.round((100 * done) / total) + '%'),
      });
      if (result.empty) {
        setStatus('Avval hujjatda matnni belgilang (sichqoncha bilan tanlang).', 'error');
      } else if (!result.changed && !result.skipped) {
        setStatus('Oʻgiradigan soʻz topilmadi.', 'ok');
      } else {
        let text = 'Tayyor! ' + result.changed + ' ta joy oʻgirildi.';
        if (result.skipped) text += ' ' + result.skipped + ' ta soʻz rasm yoki maydon ichida boʻlgani uchun oʻzgartirilmadi.';
        setStatus(text, 'ok');
      }
    } catch (error) {
      console.error(error);
      setStatus('Xatolik: ' + (error && error.message ? error.message : error), 'error');
    } finally {
      runButton.disabled = false;
    }
  }

  loadSettings();
  runButton.addEventListener('click', run);

  if (typeof Office === 'undefined') {
    setStatus('Bu oyna Word ichida ochilishi kerak.', 'error');
    return;
  }
  Office.onReady((info) => {
    if (info.host !== Office.HostType.Word) {
      setStatus('Bu oyna Word ichida ochilishi kerak.', 'error');
    } else if (!Office.context.requirements.isSetSupported('WordApi', '1.3')) {
      setStatus('Word versiyangiz eski. Word 2016 yoki undan yangisi kerak.', 'error');
    } else {
      runButton.disabled = false;
    }
  });
})();
