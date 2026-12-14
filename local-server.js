// Local GAS UI adapter. Data and uploaded photos are persisted by local-store.py.
const http = require('http');
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');

const port = Number(process.env.PORT || 4173);
const base = __dirname;
const docsDir = path.join(base, 'docs');
const photoDir = path.join(base, 'uploads');
const mimeTypes = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.svg': 'image/svg+xml'
};
const python = process.env.PYTHON || 'python';
fs.mkdirSync(photoDir, { recursive: true });
let storeQueue = Promise.resolve();

function runStore(payload) {
  const task = storeQueue.then(() => runStoreNow(payload));
  storeQueue = task.catch(() => {});
  return task;
}
function runStoreNow(payload) {
  return new Promise((resolve, reject) => {
    const child = spawn(python, [path.join(base, 'local-store.py')], { cwd: base, windowsHide: true });
    let stdout = '', stderr = '';
    child.stdout.on('data', chunk => stdout += chunk);
    child.stderr.on('data', chunk => stderr += chunk);
    child.on('error', reject);
    child.on('close', code => {
      try {
        const result = JSON.parse(stdout);
        if (code !== 0) reject(new Error(result.error || stderr || 'Penyimpanan lokal gagal.'));
        else resolve(result);
      } catch (e) { reject(new Error(stderr || e.message || 'Respons penyimpanan lokal tidak valid.')); }
    });
    child.stdin.end(JSON.stringify(payload));
  });
}
function send(res, code, body, type = 'text/html; charset=utf-8') {
  res.writeHead(code, { 'Content-Type': type, 'Cache-Control': 'no-store' });
  res.end(body);
}

const server = http.createServer(async (req, res) => {
  const pathname = new URL(req.url, 'http://localhost').pathname;
  if (pathname === '/api' && req.method === 'POST') {
    let raw = '';
    req.on('data', chunk => raw += chunk);
    req.on('end', async () => {
      try {
        const result = await runStore(JSON.parse(raw));
        send(res, 200, JSON.stringify(result), 'application/json');
      } catch (e) { send(res, 400, JSON.stringify({ error: e.message }), 'application/json'); }
    });
    return;
  }
  if (pathname.startsWith('/uploads/')) {
    const name = path.basename(decodeURIComponent(pathname.slice('/uploads/'.length)));
    const file = path.join(photoDir, name);
    if (!fs.existsSync(file)) return send(res, 404, 'Foto tidak ditemukan.');
    const ext = path.extname(file).toLowerCase();
    return send(res, 200, fs.readFileSync(file), ext === '.png' ? 'image/png' : 'image/jpeg');
  }
  const relPath = pathname === '/' ? 'index.html' : pathname.replace(/^\/+/, '');
  const staticFile = path.resolve(docsDir, relPath);
  if (staticFile.startsWith(docsDir + path.sep) && fs.existsSync(staticFile) && fs.statSync(staticFile).isFile()) {
    const ext = path.extname(staticFile).toLowerCase();
    return send(res, 200, fs.readFileSync(staticFile), mimeTypes[ext] || 'application/octet-stream');
  }
  if (pathname === '/favicon.ico') return send(res, 204, '');
  return send(res, 404, 'Not found');
});
server.listen(port, '127.0.0.1', async () => {
  try { await runStore({ fn: 'init', args: [] }); } catch (e) { console.error(e.message); }
  console.log(`Maintenance Tracker local app: http://localhost:${port}`);
  console.log(`Workbook: ${path.join(base, 'Maintenance_Tracker_Dummy.xlsx')}`);
  console.log(`Uploaded photos: ${photoDir}`);
});
