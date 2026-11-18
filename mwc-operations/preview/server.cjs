const webpack = require('webpack');
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const output = path.resolve(__dirname, '../temp/preview');
webpack({
  mode: 'development', entry: path.join(__dirname, 'entry.tsx'), devtool: false,
  output: { path: output, filename: 'preview.js' }, resolve: { extensions: ['.tsx', '.ts', '.js'] },
  module: { rules: [{ test: /\.(tsx?|scss)$/, exclude: /node_modules/, use: path.join(__dirname, 'loader.cjs') }] }
}, (error, stats) => {
  if (error || stats.hasErrors()) { console.error(error || stats.toString({ all: false, errors: true })); process.exitCode = 1; return; }
  http.createServer((request, response) => {
    if (request.url.split('?')[0] === '/preview.js') { response.setHeader('Content-Type', 'application/javascript'); fs.createReadStream(path.join(output, 'preview.js')).pipe(response); }
    else { response.setHeader('Content-Type', 'text/html'); response.end('<!doctype html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>MWC Operations Preview</title><style>body{margin:0;background:#f5f7f4}</style></head><body><div id="app"></div><script src="/preview.js"></script></body></html>'); }
  }).listen(4173, '127.0.0.1', () => console.log('Local preview: http://127.0.0.1:4173'));
});
