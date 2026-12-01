import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const outDir = path.resolve(__dirname, '../store/assets');
fs.mkdirSync(outDir, { recursive: true });

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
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

function encodePng(width, height, rgba) {
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  const stride = width * 4 + 1;
  const raw = Buffer.alloc(stride * height);
  for (let y = 0; y < height; y++) {
    raw[y * stride] = 0;
    rgba.copy(raw, y * stride + 1, y * width * 4, (y + 1) * width * 4);
  }
  const idat = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([sig, pngChunk('IHDR', ihdr), pngChunk('IDAT', idat), pngChunk('IEND', Buffer.alloc(0))]);
}

function blendPixel(buf, size, x, y, r, g, b, a) {
  if (x < 0 || y < 0 || x >= size || y >= size || a <= 0) return;
  const idx = (y * size + x) * 4;
  const sa = a / 255;
  const da = buf[idx + 3] / 255;
  const outA = sa + da * (1 - sa);
  if (outA <= 0) return;
  buf[idx] = Math.round((r * sa + buf[idx] * da * (1 - sa)) / outA);
  buf[idx + 1] = Math.round((g * sa + buf[idx + 1] * da * (1 - sa)) / outA);
  buf[idx + 2] = Math.round((b * sa + buf[idx + 2] * da * (1 - sa)) / outA);
  buf[idx + 3] = Math.round(outA * 255);
}

function pointInPolygon(px, py, pts) {
  let inside = false;
  for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
    const xi = pts[i][0], yi = pts[i][1];
    const xj = pts[j][0], yj = pts[j][1];
    if (((yi > py) !== (yj > py)) && (px < ((xj - xi) * (py - yi)) / (yj - yi + 1e-9) + xi)) {
      inside = !inside;
    }
  }
  return inside;
}

const size = 300;
const rgba = Buffer.alloc(size * size * 4);
const radius = size * 0.22;

for (let y = 0; y < size; y++) {
  for (let x = 0; x < size; x++) {
    const cx = Math.min(Math.max(x + 0.5, radius), size - radius);
    const cy = Math.min(Math.max(y + 0.5, radius), size - radius);
    const dist = Math.hypot(x + 0.5 - cx, y + 0.5 - cy);
    const alpha = Math.max(0, Math.min(1, radius - dist + 0.5));
    if (alpha <= 0) continue;
    const t = (x + y) / (2 * size);
    let r, g, b;
    if (t < 0.55) {
      const u = t / 0.55;
      r = Math.round(116 + (99 - 116) * u);
      g = Math.round(39 + (68 - 39) * u);
      b = Math.round(116 + (198 - 116) * u);
    } else {
      const u = (t - 0.55) / 0.45;
      r = Math.round(99 + (15 - 99) * u);
      g = Math.round(68 + (168 - 68) * u);
      b = Math.round(198 + (180 - 198) * u);
    }
    blendPixel(rgba, size, x, y, r, g, b, Math.round(alpha * 255));
  }
}

const bolt = [
  [0.56, 0.16],
  [0.27, 0.55],
  [0.49, 0.55],
  [0.41, 0.85],
  [0.74, 0.44],
  [0.52, 0.44]
].map(([nx, ny]) => [nx * size, ny * size]);

for (let y = 0; y < size; y++) {
  for (let x = 0; x < size; x++) {
    let hits = 0;
    for (let sy = 0; sy < 4; sy++) {
      for (let sx = 0; sx < 4; sx++) {
        if (pointInPolygon(x + (sx + 0.5) / 4, y + (sy + 0.5) / 4, bolt)) hits++;
      }
    }
    if (hits > 0) blendPixel(rgba, size, x, y, 255, 255, 255, Math.round((hits / 16) * 255));
  }
}

const dotX = size * 0.76, dotY = size * 0.24, dotR = size * 0.075;
for (let y = 0; y < size; y++) {
  for (let x = 0; x < size; x++) {
    const a = Math.max(0, Math.min(1, dotR - Math.hypot(x + 0.5 - dotX, y + 0.5 - dotY) + 0.5));
    if (a > 0) blendPixel(rgba, size, x, y, 190, 252, 255, Math.round(a * 245));
  }
}

const outPath = path.join(outDir, 'logo-300x300.png');
fs.writeFileSync(outPath, encodePng(size, size, rgba));
console.log(`Generated Edge Store logo -> ${outPath}`);
