# Lotin ↔ Кирилл for Word

A Word add-in that transliterates Uzbek text between Cyrillic, the 1995 Latin alphabet (`oʻ`, `sh`) and the 2026
Latin alphabet (`ö`, `ş`) right inside the document, using the
[lotin-kirill](https://github.com/diyorbek/lotin-kirill) library (v1.2.0, MIT, bundled in `lib/`).

It adds a **Lotin ↔ Кирилл** button to Word's Home tab. The panel converts the whole document (body, tables,
headers, footers, footnotes) or just the selection. It replaces word by word, so bold, italic, colours and fonts
stay where they were. Words that rules link across a space, like `25 март` → `25-mart`, are converted together.

Works in Word on the web (free with a personal Microsoft account), Microsoft 365, and Office 2021 or later on Windows
and Mac. It needs Word API 1.3, so volume-licensed Word 2016 and 2019 can't run it.

**Installing it:** see [QOLLANMA.md](QOLLANMA.md) (in Uzbek, for the person using it).

## Limits

- Text in text boxes and shapes is not converted.
- A word glued to a picture (no space between) is left as it is, so the picture is never deleted.
- If one word mixes formatting (half bold), the whole word takes the formatting of its first letter.
- Each round trip to Word is a separate undo step, so undoing a whole-document conversion may take several
  Ctrl+Z presses. Keep a copy of big documents.

## Files

| File | What it is |
| --- | --- |
| `taskpane.html`, `taskpane.css`, `taskpane.js` | The panel |
| `convert.js` | Walks the document through the Word API and replaces words |
| `plan.js` | Decides which words to replace so the result matches converting the whole paragraph at once |
| `commands.html` | Empty function file Word requires for a ribbon button |
| `lib/` | lotin-kirill browser builds and licence |
| `manifest.template.xml`, `install-windows.template.cmd`, `QOLLANMA.template.md` | Filled with the hosting address by `tools/make-manifest.mjs` |

## Hosting

Word loads the panel over HTTPS, so the files must be hosted. With GitHub Pages:

```sh
node tools/make-manifest.mjs https://<user>.github.io/<repo>/   # writes manifest.xml, install-windows.cmd, QOLLANMA.md
git add -A && git commit -m "Set hosting address" && git push
```

Then turn on Pages for the repo (branch `main`, folder `/`).

## Tests

```sh
node tests/run.cjs
```

They check the replacement plan against the real library, and run `convert.js` against a small fake of the Word API.
Nothing here was run inside real Word yet.

## Updating the library

```sh
npm pack lotin-kirill@latest && tar xzf lotin-kirill-*.tgz
cp package/dist/index.umd.js lib/lotin-kirill.umd.js
cp package/dist/exceptions.umd.js lib/lotin-kirill-exceptions.umd.js
node tests/run.cjs
```
