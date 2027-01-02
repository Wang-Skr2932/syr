const http = require('http');
const fs = require('fs');
const path = require('path');
const os = require('os');

const PORT = Number(process.env.PORT) || 8080;
const ROOT = __dirname;

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.webmanifest': 'application/manifest+json; charset=utf-8'
};

function getLocalIPs() {
  const interfaces = os.networkInterfaces();
  const ips = [];
  for (const name of Object.keys(interfaces)) {
    for (const iface of interfaces[name] || []) {
      if (iface.family === 'IPv4' && !iface.internal) {
        ips.push(iface.address);
      }
    }
  }
  return ips;
}

const server = http.createServer((req, res) => {
  const reqPath = (req.url || '/').split('?')[0];
  let safePath = path.normalize(reqPath).replace(/^(\.\.[/\\])+/, '');
  if (safePath === '/' || safePath === '\\') safePath = '/Index.html';

  const filePath = path.join(ROOT, safePath);
  if (!filePath.startsWith(ROOT)) {
    res.writeHead(403);
    res.end('Forbidden');
    return;
  }

  fs.readFile(filePath, (err, content) => {
    if (err) {
      res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
      res.end('ไม่พบไฟล์: ' + reqPath);
      return;
    }
    const ext = path.extname(filePath).toLowerCase();
    res.writeHead(200, {
      'Content-Type': MIME_TYPES[ext] || 'application/octet-stream',
      'Cache-Control': ext === '.html' || ext === '.js' ? 'no-cache' : 'public, max-age=86400'
    });
    res.end(content);
  });
});

server.listen(PORT, '0.0.0.0', () => {
  const ips = getLocalIPs();
  console.log('');
  console.log('===============================================');
  console.log('  ระบบเบิก-จ่ายยาน้ำ (พร้อมเปิดบนคอมและมือถือ)');
  console.log('===============================================');
  console.log(`  เปิดบนคอมพิวเตอร์ : http://localhost:${PORT}/`);
  if (ips.length > 0) {
    ips.forEach(ip => {
      console.log(`  เปิดบนโทรศัพท์   : http://${ip}:${PORT}/`);
    });
  } else {
    console.log('  (ไม่พบ Wi-Fi/LAN IP กรุณาเชื่อมต่อเครือข่ายเดียวกันกับโทรศัพท์)');
  }
  console.log('-----------------------------------------------');
  console.log('  วิธีเพิ่มไอคอนลงหน้าจอมือถือ:');
  console.log('  - iPhone (Safari): กดแชร์ -> เพิ่มไปยังหน้าจอโฮม');
  console.log('  - Android (Chrome): กดจุด 3 จุด -> เพิ่มลงในหน้าจอหลัก');
  console.log('  กด Ctrl+C เพื่อปิดโปรแกรม');
  console.log('===============================================');
  console.log('');
});
