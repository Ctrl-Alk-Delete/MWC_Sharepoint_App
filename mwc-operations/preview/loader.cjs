const ts = require('typescript');
const fs = require('node:fs');
const path = require('node:path');
module.exports = function(source) {
  if (this.resourcePath.endsWith('.scss')) {
    const compiled = path.resolve(__dirname, '../lib', path.relative(path.resolve(__dirname, '../src'), this.resourcePath) + '.css');
    const css = fs.readFileSync(compiled, 'utf8').replace(/:global\s+/g, '');
    return `const style=document.createElement('style');style.textContent=${JSON.stringify(css)};document.head.appendChild(style);export default {operations:'operations'};`;
  }
  return ts.transpileModule(source, { compilerOptions: { jsx: ts.JsxEmit.React, target: ts.ScriptTarget.ES2020, module: ts.ModuleKind.ESNext } }).outputText;
};
