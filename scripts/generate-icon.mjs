/**
 * Generates crisp PNG icons (180, 192, 256, 512) and Windows .ico icon
 * for Electron Desktop, Web/iPhone PWA, and Android Capacitor using pure Node.js (zlib).
 */
import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';

const ROOT = process.cwd();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function encodePNG(width, height, rgba) {
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const stride = width * 4;
  const raw = Buffer.alloc((stride + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (stride + 1)] = 0; // filter None
    rgba.copy(raw, y * (stride + 1) + 1, y * stride, (y + 1) * stride);
  }
  const compressed = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    sig,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', compressed),
    pngChunk('IEND', Buffer.alloc(0)),
  ]);
}

function blendPixel(buf, width, height, x, y, r, g, b, a) {
  if (x < 0 || y < 0 || x >= width || y >= height || a <= 0) return;
  const idx = (y * width + x) * 4;
  const srcA = Math.min(1, Math.max(0, a));
  const dstA = buf[idx + 3] / 255;
  const outA = srcA + dstA * (1 - srcA);
  if (outA <= 0) return;
  buf[idx] = Math.round((r * srcA + buf[idx] * dstA * (1 - srcA)) / outA);
  buf[idx + 1] = Math.round((g * srcA + buf[idx + 1] * dstA * (1 - srcA)) / outA);
  buf[idx + 2] = Math.round((b * srcA + buf[idx + 2] * dstA * (1 - srcA)) / outA);
  buf[idx + 3] = Math.round(outA * 255);
}

function distToSegment(px, py, x1, y1, x2, y2) {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const lenSq = dx * dx + dy * dy;
  let t = lenSq === 0 ? 0 : ((px - x1) * dx + (py - y1) * dy) / lenSq;
  t = Math.max(0, Math.min(1, t));
  const cx = x1 + t * dx;
  const cy = y1 + t * dy;
  return Math.hypot(px - cx, py - cy);
}

/**
 * Draw a clean maritime shipping container + emerald audit checkmark icon.
 */
function renderIconRGBA(size) {
  const buf = Buffer.alloc(size * size * 4);
  const s = size;
  const radius = s * 0.22;

  for (let y = 0; y < s; y++) {
    for (let x = 0; x < s; x++) {
      const nx = x / s;
      const ny = y / s;

      // Rounded-square SDF background
      const cx = Math.abs(x + 0.5 - s / 2) - (s / 2 - radius);
      const cy = Math.abs(y + 0.5 - s / 2) - (s / 2 - radius);
      const outsideDist = Math.hypot(Math.max(cx, 0), Math.max(cy, 0)) + Math.min(Math.max(cx, cy), 0) - radius;
      const bgAlpha = Math.max(0, Math.min(1, 0.5 - outsideDist));
      if (bgAlpha <= 0) continue;

      // Deep ocean navy gradient (#0B192C -> #1D4ED8)
      const t = Math.min(1, Math.max(0, nx * 0.35 + ny * 0.65));
      const bgR = Math.round(11 + (29 - 11) * t);
      const bgG = Math.round(25 + (78 - 25) * t);
      const bgB = Math.round(44 + (216 - 44) * t);
      blendPixel(buf, s, s, x, y, bgR, bgG, bgB, bgAlpha);

      // Subtle glossy top highlight arc
      const glowDist = Math.hypot((nx - 0.3) * 1.2, (ny - 0.12) * 1.6);
      if (glowDist < 0.55) {
        const gA = (1 - glowDist / 0.55) * 0.14 * bgAlpha;
        blendPixel(buf, s, s, x, y, 147, 197, 253, gA);
      }

      // Shipping Container body (crisp white/ice-blue corrugated container box)
      const boxL = s * 0.16;
      const boxR = s * 0.84;
      const boxT = s * 0.28;
      const boxB = s * 0.66;
      const boxRad = s * 0.045;

      const bx = Math.abs(x + 0.5 - (boxL + boxR) / 2) - ((boxR - boxL) / 2 - boxRad);
      const by = Math.abs(y + 0.5 - (boxT + boxB) / 2) - ((boxB - boxT) / 2 - boxRad);
      const boxDist = Math.hypot(Math.max(bx, 0), Math.max(by, 0)) + Math.min(Math.max(bx, by), 0) - boxRad;
      const boxAlpha = Math.max(0, Math.min(1, 0.5 - boxDist));

      if (boxAlpha > 0) {
        // Corrugated vertical ribs inside container
        const insideRibArea = x > boxL + s * 0.055 && x < boxR - s * 0.055 && y > boxT + s * 0.055 && y < boxB - s * 0.055;
        let cr = 240, cg = 247, cb = 255;
        if (insideRibArea) {
          const ribPhase = ((x - boxL) / (s * 0.075)) % 1;
          if (ribPhase < 0.42) {
            cr = 191;
            cg = 219;
            cb = 254;
          } else {
            cr = 255;
            cg = 255;
            cb = 255;
          }
        }
        blendPixel(buf, s, s, x, y, cr, cg, cb, boxAlpha * 0.96);
      }

      // Stylized ocean wave bar below container
      const waveY = s * 0.75 + Math.sin(nx * Math.PI * 3.5) * (s * 0.022);
      if (nx >= 0.18 && nx <= 0.64 && Math.abs(y - waveY) <= s * 0.022) {
        const wAlpha = Math.max(0, 1 - Math.abs(y - waveY) / (s * 0.024));
        blendPixel(buf, s, s, x, y, 56, 189, 248, wAlpha * 0.9);
      }

      // Emerald Audit Checkmark Badge (bottom-right)
      const badgeCx = s * 0.72;
      const badgeCy = s * 0.69;
      const badgeR = s * 0.19;
      const bDist = Math.hypot(x + 0.5 - badgeCx, y + 0.5 - badgeCy);

      // White ring border around badge
      const ringAlpha = Math.max(0, Math.min(1, badgeR + s * 0.028 - bDist));
      if (ringAlpha > 0) {
        blendPixel(buf, s, s, x, y, 15, 23, 42, ringAlpha * 0.85);
      }
      const badgeAlpha = Math.max(0, Math.min(1, badgeR - bDist));
      if (badgeAlpha > 0) {
        blendPixel(buf, s, s, x, y, 16, 185, 129, badgeAlpha);
      }

      // Crisp white checkmark inside badge
      const p1x = badgeCx - badgeR * 0.42;
      const p1y = badgeCy + badgeR * 0.02;
      const p2x = badgeCx - badgeR * 0.10;
      const p2y = badgeCy + badgeR * 0.34;
      const p3x = badgeCx + badgeR * 0.44;
      const p3y = badgeCy - badgeR * 0.30;

      const d1 = distToSegment(x + 0.5, y + 0.5, p1x, p1y, p2x, p2y);
      const d2 = distToSegment(x + 0.5, y + 0.5, p2x, p2y, p3x, p3y);
      const checkDist = Math.min(d1, d2);
      const strokeHalf = badgeR * 0.15;
      const checkAlpha = Math.max(0, Math.min(1, strokeHalf + 0.75 - checkDist));
      if (checkAlpha > 0) {
        blendPixel(buf, s, s, x, y, 255, 255, 255, checkAlpha);
      }
    }
  }
  return buf;
}

/**
 * Wrap a 256x256 PNG inside a valid Windows .ico container (Vista+ PNG-in-ICO format).
 */
function createIcoFromPngs(pngEntries) {
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0); // reserved
  header.writeUInt16LE(1, 2); // type = 1 (ICO)
  header.writeUInt16LE(pngEntries.length, 4);

  const dirEntries = [];
  let offset = 6 + pngEntries.length * 16;

  for (const { size, buffer } of pngEntries) {
    const entry = Buffer.alloc(16);
    entry[0] = size >= 256 ? 0 : size;
    entry[1] = size >= 256 ? 0 : size;
    entry[2] = 0;
    entry[3] = 0;
    entry.writeUInt16LE(1, 4); // color planes
    entry.writeUInt16LE(32, 6); // bpp
    entry.writeUInt32LE(buffer.length, 8);
    entry.writeUInt32LE(offset, 12);
    dirEntries.push(entry);
    offset += buffer.length;
  }

  return Buffer.concat([header, ...dirEntries, ...pngEntries.map((e) => e.buffer)]);
}

function ensureDir(dirPath) {
  fs.mkdirSync(dirPath, { recursive: true });
}

function main() {
  const assetsDir = path.join(ROOT, 'assets');
  const publicIconsDir = path.join(ROOT, 'public', 'icons');
  ensureDir(assetsDir);
  ensureDir(publicIconsDir);

  const sizes = [32, 48, 72, 96, 144, 180, 192, 256, 512];
  const pngs = {};

  for (const sz of sizes) {
    const rgba = renderIconRGBA(sz);
    pngs[sz] = encodePNG(sz, sz, rgba);
  }

  fs.writeFileSync(path.join(assetsDir, 'icon.png'), pngs[512]);
  fs.writeFileSync(
    path.join(assetsDir, 'icon.ico'),
    createIcoFromPngs([
      { size: 32, buffer: pngs[32] },
      { size: 48, buffer: pngs[48] },
      { size: 256, buffer: pngs[256] },
    ])
  );

  fs.writeFileSync(path.join(publicIconsDir, 'apple-touch-icon.png'), pngs[180]);
  fs.writeFileSync(path.join(publicIconsDir, 'icon-192.png'), pngs[192]);
  fs.writeFileSync(path.join(publicIconsDir, 'icon-512.png'), pngs[512]);
  fs.writeFileSync(path.join(publicIconsDir, 'favicon.png'), pngs[48]);

  // Populate Android Capacitor mipmap launcher icons if android/ exists
  const androidRes = path.join(ROOT, 'android', 'app', 'src', 'main', 'res');
  if (fs.existsSync(androidRes)) {
    const androidSizes = {
      'mipmap-mdpi': 48,
      'mipmap-hdpi': 72,
      'mipmap-xhdpi': 96,
      'mipmap-xxhdpi': 144,
      'mipmap-xxxhdpi': 192,
    };
    for (const [folder, sz] of Object.entries(androidSizes)) {
      const targetDir = path.join(androidRes, folder);
      if (fs.existsSync(targetDir)) {
        fs.writeFileSync(path.join(targetDir, 'ic_launcher.png'), pngs[sz]);
        fs.writeFileSync(path.join(targetDir, 'ic_launcher_round.png'), pngs[sz]);
        fs.writeFileSync(path.join(targetDir, 'ic_launcher_foreground.png'), pngs[sz]);
      }
    }
  }

  console.log('Generated desktop, PWA, and Android icons successfully.');
}

main();
