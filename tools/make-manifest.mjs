// Writes manifest.xml, install-windows.cmd and QOLLANMA.md for the address where the add-in's files are hosted.
// Usage: node tools/make-manifest.mjs https://<user>.github.io/<repo>/
import { readFileSync, writeFileSync } from 'node:fs';

const base = process.argv[2];
if (!base || !/^https:\/\/[^\s"<>&]+\/$/.test(base)) {
  console.error('Give the https address of the hosted files, ending with a slash.');
  process.exit(1);
}
const root = new URL('..', import.meta.url);
const read = (name) => readFileSync(new URL(name, root), 'utf8');
const manifest = read('manifest.template.xml').replaceAll('{{BASE_URL}}', base);
const id = manifest.match(/<Id>([^<]+)<\/Id>/)[1];

writeFileSync(new URL('manifest.xml', root), manifest);
writeFileSync(
  new URL('install-windows.cmd', root),
  read('install-windows.template.cmd').replaceAll('{{BASE_URL}}', base).replaceAll('{{ADDIN_ID}}', id).replace(/\r?\n/g, '\r\n'),
);
writeFileSync(new URL('QOLLANMA.md', root), read('QOLLANMA.template.md').replaceAll('{{BASE_URL}}', base));
console.log('manifest.xml, install-windows.cmd and QOLLANMA.md written for ' + base);
