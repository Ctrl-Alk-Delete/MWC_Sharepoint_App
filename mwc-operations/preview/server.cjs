const webpack = require('webpack');
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const output = path.resolve(__dirname, '../temp/preview');
function samplePdf() {
  const stream = 'BT /F1 24 Tf 48 720 Td (Synthetic job document preview) Tj 0 -40 Td /F1 12 Tf (No SharePoint requests or client data.) Tj ET';
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', `<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`
  ];
  let pdf = '%PDF-1.4\n'; const offsets = [0];
  objects.forEach((object, index) => { offsets.push(Buffer.byteLength(pdf)); pdf += `${index + 1} 0 obj\n${object}\nendobj\n`; });
  const start = Buffer.byteLength(pdf); pdf += `xref\n0 6\n0000000000 65535 f \n${offsets.slice(1).map(offset => String(offset).padStart(10, '0') + ' 00000 n ').join('\n')}\ntrailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${start}\n%%EOF`;
  return pdf;
}
webpack({
  mode: 'development', entry: path.join(__dirname, 'entry.tsx'), devtool: false,
  output: { path: output, filename: 'preview.js' }, resolve: { extensions: ['.tsx', '.ts', '.js'] },
  module: { rules: [{ test: /\.(tsx?|scss)$/, exclude: /node_modules/, use: path.join(__dirname, 'loader.cjs') }] }
}, (error, stats) => {
  if (error || stats.hasErrors()) { console.error(error || stats.toString({ all: false, errors: true })); process.exitCode = 1; return; }
  http.createServer((request, response) => {
    if (request.url.split('?')[0] === '/sample-preview.pdf') { response.setHeader('Content-Type', 'application/pdf'); response.end(samplePdf()); }
    else if (request.url.split('?')[0] === '/preview.js') { response.setHeader('Content-Type', 'application/javascript'); fs.createReadStream(path.join(output, 'preview.js')).pipe(response); }
    else { response.setHeader('Content-Type', 'text/html'); response.end('<!doctype html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>MWC Operations Preview</title><style>body{margin:0;background:#f5f7f4}</style></head><body><div id="app"></div><script src="/preview.js"></script></body></html>'); }
  }).listen(4173, '127.0.0.1', () => console.log('Local preview: http://127.0.0.1:4173'));
});
