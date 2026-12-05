// Load the UMD bundles the way a browser would (into a global), so tests use the same files as the add-in.
const fs = require('fs'), vm = require('vm'), path = require('path');
module.exports = function load(dir) {
  const ctx = { self: {} }; ctx.globalThis = ctx; vm.createContext(ctx);
  for (const f of ['lotin-kirill.umd.js', 'lotin-kirill-exceptions.umd.js'])
    vm.runInContext(fs.readFileSync(path.join(dir, f), 'utf8'), ctx);
  return ctx.lotinKirill;
};
